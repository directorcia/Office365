> Replacement for the GitHub wiki page **Microsoft 365 AI Readiness Export ‐ Execution and Operations Guide**.
>
> Wiki page URL: https://github.com/directorcia/Office365/wiki/Microsoft-365-AI-Readiness-Export-%E2%80%90-Execution-and-Operations-Guide
>
> Wiki repo file: `Microsoft-365-AI-Readiness-Export-‐-Execution-and-Operations-Guide.md` (the hyphen before "Execution" is Unicode U+2010, not an ASCII hyphen).
>
> This file is the full updated page. It was not pushed to the wiki. Paste it over that page when you want the wiki updated. Script version covered here: 1.5.1. The folder README is `AI-Ready/README.md`.

# Microsoft 365 AI Readiness Export ‐ Execution and Operations Guide

This guide documents how `m365-ai-ready-export.ps1` (version 1.5.1) executes, what each collector reads, how sign-in and permissions work, and how to run it without changing the tenant.

## 1. What this script does

`AI-Ready/m365-ai-ready-export.ps1` is a read-only assessment script. It:

- Connects to Microsoft Graph and, when the modules are available, to Exchange Online, Purview, Teams, and SharePoint PnP.
- Collects tenant configuration and aggregate usage signals used to talk about AI and Copilot readiness.
- Writes readiness flags, a score, and discussion prompts.
- Writes one JSON file on the machine that ran the script. It does not upload that file.

It does not read email bodies, file contents, or chat messages.

Read-only guarantee:

- Data collection uses Graph HTTP GET, plus read cmdlets (`Get-EXOMailbox`, `Get-Label`, `Get-LabelPolicy`, `Get-AutoSensitivityLabelPolicy`, `Get-DlpCompliancePolicy`, `Get-RetentionCompliancePolicy`, `Get-PnPTenant`, `Get-PnPTenantSite`, `Get-CsTeamsMeetingPolicy`).
- The script does not call `Set-`, `New-`, `Remove-`, `Add-`, `Enable-`, or `Disable-` cmdlets against Microsoft 365.
- It does not grant consent and does not create or update directory objects.
- The report file is written only after PowerShell's `ShouldProcess` check. `-WhatIf` does not write it.

The score is a discussion aid. `OverallReadiness` is `strong` (75 or above), `moderate` (50 to 74), `foundational` (below 50), or `unknown`. `TopRisks` and `QuickWins` are observations to discuss with the customer. They are not a judgement of earlier recommendations.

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

## 2. Inputs and runtime parameters

### 2.1 Sign-in

- `-TenantId` (optional string): Tenant ID or domain. Required for certificate sign-in.
- `-GraphClientId` (optional string): App registration client ID. Default is the Microsoft public client `04b07795-8ddb-461a-bbee-02f9e1bf7b46`.
- `-ClientId`: Alias of `-GraphClientId`. Use this for the customer's own app registration.
- `-GraphScopes` (optional string array): Replaces the delegated scope list. Omit it. A custom app then requests only the read permissions in section 4.
- `-RequestRequiredGraphScopesUpFront` (switch): Asks for that read list before collection. On the default public client the script still falls back to `.default`.
- `-GraphCertificateThumbprint` (optional string): Certificate in `CurrentUser\My` or `LocalMachine\My` for app-only Graph.
- `-GraphCertificatePath` (optional string): PFX path for app-only Graph.
- `-GraphCertificatePasswordEnvironmentVariable` (optional string): Name of the environment variable that holds the PFX password. Not the password itself.
- `-NonInteractive` (switch): No browser, clipboard, prompt, or device code.
- `-Headless` (switch): Same as `-NonInteractive`.
- `-ForceInteractiveTeamsPnPLogin` (switch): Forces a new Teams sign-in instead of reusing a session.

### 2.2 Output and collection switches

- `-OutputPath` (optional string): JSON path. Default is `.\AIReadiness_yyyyMMdd_HHmmss.json` in the current directory.
- `-IncludeSampling` (switch): Limits the SharePoint and OneDrive site list to `-SampleSize`. Off by default. Without it, every site from `Get-PnPTenantSite -IncludeOneDriveSites` is listed, including OneDrive personal sites. "Sampled site summaries" is not the default.
- `-SampleSize` (int, default 200, range 1 to 5000): Cap used only with `-IncludeSampling`.
- `-IncludeDiagnostics` (switch): Keeps `CollectorTimings` in the JSON.
- `-IncludeDetailedData` (switch): Includes full Secure Score control profiles and a longer score history (10 instead of 5).
- `-FailOnCollectorError` (switch): Exit code 3 when the run finished but at least one collector failed. Without it, that run still exits 0.
- `-CoreOnly` (switch): Runs the 12 core collectors and skips the 8 advanced collectors. The `OverallScore` from that run is not comparable to a full run. See [Comparing scores](#comparing-scores).
- `-IncludeCollector` (string array): Runs only the named collectors. Validated against the real section names.
- `-ExcludeCollector` (string array): Skips the named collectors. Validated against the same names. `-ExcludeCollector` and `-CoreOnly` win over `-IncludeCollector`.
- `-Anonymize` (switch): In the written JSON, hashes `Metadata.ExecutingAdmin` and SharePoint or OneDrive site URLs. Also hashes email addresses and those URLs inside other strings, such as errors. Does not change the score.
- `-SiteCountsOnly` (switch): Omits per-site rows from the written JSON and keeps aggregate counts. Does not change the score.
- `-WhatIf`: Shows the output path and does not write the file. Collection still runs.
- `-Confirm`: Prompts before the file is written.

### 2.3 Optional workload certificates

Each workload can use its own app id, organization, thumbprint, PFX path, and password-variable name. In headless mode, an omitted app id falls back to the Graph client id, and an omitted certificate falls back to the Graph certificate.

- Exchange: `-ExchangeAppId`, `-ExchangeOrganization`, `-ExchangeCertificateThumbprint`, `-ExchangeCertificatePath`, `-ExchangeCertificatePasswordEnvironmentVariable`
- Purview: `-IppsAppId`, `-IppsOrganization`, `-IppsCertificateThumbprint`, `-IppsCertificatePath`, `-IppsCertificatePasswordEnvironmentVariable`
- Teams: `-TeamsAppId`, `-TeamsOrganization`, `-TeamsCertificateThumbprint`, `-TeamsCertificatePath`, `-TeamsCertificatePasswordEnvironmentVariable`
- PnP: `-PnPClientId`, `-PnPCertificateThumbprint`, `-PnPCertificatePath`, `-PnPCertificatePasswordEnvironmentVariable`

`-PnPClientId` falls back to the environment variables `ENTRAID_APP_ID`, `ENTRAID_CLIENT_ID`, and `PNP_CLIENT_ID`.

### 2.4 Internal parameters

Do not pass these yourself. The parent process starts a child PowerShell process with them so PnP.PowerShell is not loaded into the parent.

- `-SharePointCollectionChild`
- `-SharePointAdminUrl`

### 2.5 Collector names accepted by `-IncludeCollector` and `-ExcludeCollector`

Core: `Metadata`, `Licensing`, `Identity`, `ConditionalAccess`, `DataGovernance`, `SharePointOneDrive`, `Exchange`, `Teams`, `SearchIndex`, `Apps`, `SecureScore`, `AdoptionSignals`.

Advanced: `IdentityAccessAdvanced`, `DataProtectionAdvanced`, `SharePointExposureAdvanced`, `TeamsAdvanced`, `SearchSemanticAdvanced`, `EndpointAppAdvanced`, `AdoptionAdvanced`, `AppGovernanceAdvanced`.

Skipped collectors are written into the JSON with `Status` `skipped` and a reason, and repeated on `Metadata.SkippedCollectors` and `Metadata.CollectorSelection`. Summary sections still run.

A `-CoreOnly` score is not comparable to a full run. The eight advanced collectors are skipped, so the fields they would have supplied are `not collected`. A `not collected` value is omitted from `OverallScore`: it adds neither points nor weight, and it is not treated as a failed check. Each domain score uses only the checks that returned a value. A domain with no measured check is dropped from the average. The score is calculated over less data, so the number is a different measurement. The same rule applies to `-IncludeCollector` and `-ExcludeCollector`.

`OverallScore` reads these advanced inputs, and `-CoreOnly` omits them:

- Phishing-resistant MFA coverage from `IdentityAccessAdvanced`. Core `Identity` can already hold that coverage. The score reads the advanced section.
- Enforced DLP count and enabled retention count from `DataProtectionAdvanced`. Core `DataGovernance` holds the policy lists. The score reads the advanced counts.
- Anyone-link site count from `SharePointExposureAdvanced`. When that collector is skipped and `SharePointOneDrive.ExternalSharingLevel` is `ExternalUserAndGuestSharing`, the anyone-links check stays in the content score and is scored as present, which earns zero points on that weight. Completeness then counts half of that weight. For any other sharing level, a skipped `SharePointExposureAdvanced` leaves the anyone-links check out.
- Adoption trend from `AdoptionAdvanced`, included only when `TrendSignal` is `reported`.
- Device compliance percent from `EndpointAppAdvanced`. That input is the whole endpoint domain, so skipping the collector removes the domain from the average.

`TeamsAdvanced`, `SearchSemanticAdvanced`, and `AppGovernanceAdvanced` are not inputs to `OverallScore`. App governance remains a risk note. `ConfidenceAdjustedScore` is `OverallScore` multiplied by `DataCompleteness.CompletenessPercent`, so omitted checks lower that adjusted figure. The printed readiness score is `OverallScore`.

On one tenant, a full run scored 42 and a `-CoreOnly` run scored 30.36. Compare scores only between runs that use the same collector set: full with full, `-CoreOnly` with `-CoreOnly`, or the same `-IncludeCollector` and `-ExcludeCollector` choices. Use a full run for the baseline and for any score you show a customer. `-Anonymize` and `-SiteCountsOnly` do not change the score. The same explanation is in [Comparing scores](#comparing-scores).

## 3. Prerequisites

### 3.1 PowerShell

PowerShell 7.0 or later.

### 3.2 Modules

Optional. Missing modules produce `not collected` sections, not a failed run.

- Microsoft Graph PowerShell, only to reuse an existing `Connect-MgGraph` session.
- PnP.PowerShell, for SharePoint tenant settings and the site list. Loaded in the child process only.
- ExchangeOnlineManagement, for mailboxes and the Purview compliance session.
- MicrosoftTeams, for the Teams meeting policy.

### 3.3 Identity

Use an account, or an app registration, that can read the configuration in section 4. The script does not elevate that account and does not grant missing permissions.

## 4. Permission model

### 4.1 Read permissions for a customer app

Delegated sign-in with `-ClientId` (any client id other than `04b07795-8ddb-461a-bbee-02f9e1bf7b46`) requests only:

- `AuditLog.Read.All`
- `DeviceManagementManagedDevices.Read.All`
- `Directory.Read.All`
- `ExternalConnection.Read.All`
- `Group.Read.All`
- `InformationProtectionPolicy.Read.All`
- `Organization.Read.All`
- `Policy.Read.All`
- `Reports.Read.All`
- `RoleManagement.Read.Directory`
- `SecurityEvents.Read.All`
- `SharePointTenantSettings.Read.All`

`SharePointTenantSettings.Read.All` and `RoleManagement.Read.Directory` are read-only. The first covers `GET /admin/sharepoint/settings`. The second covers PIM eligibility schedules and active assignment schedules. `Directory.Read.All` still covers permanent `roleAssignments`.

Scopes are sent as `https://graph.microsoft.com/<permission>`. `-GraphScopes` overrides this list. A warning is printed if that override contains a write-style permission (`ReadWrite`, `FullControl`, or `Mail.Send`).

`Directory.Read.All` also satisfies the narrower checks for `Organization.Read.All`, `Group.Read.All`, `User.Read.All`, `GroupMember.Read.All`, and `Application.Read.All`. A `*.ReadWrite.All` grant satisfies the matching `*.Read.All` check. That lets an older token still be recognised. It is not a request for write access.

### 4.2 What these twelve permissions cover

With the twelve permissions granted, the Graph GET calls in the collectors are covered, including:

| Graph call | Permission | What a granted call returns |
| --- | --- | --- |
| `GET /v1.0/admin/sharepoint/settings` | `SharePointTenantSettings.Read.All` | Tenant sharing settings when PnP did not return a sharing level. No site URLs. |
| `GET /v1.0/roleManagement/directory/roleEligibilitySchedules` | `RoleManagement.Read.Directory` | PIM eligibility counts. |
| `GET /v1.0/roleManagement/directory/roleAssignmentSchedules` | `RoleManagement.Read.Directory` | Active PIM assignment-schedule count. |

A `not collected` result after those permissions are granted is not a scope the script left out. For the SharePoint fallback, a 403 means consent is missing. For the PIM schedules, the usual remaining cause is a tenant without Entra ID P2. The script reports that error instead of claiming PIM is off.

Exchange, Purview, Teams meeting policy, and PnP site inventory are not Graph calls. The twelve permissions do not authorize them. Each needs its own session or certificate. Those cmdlets are still reads.

### 4.3 Default public client

With no `-ClientId`, device-code sign-in uses client `04b07795-8ddb-461a-bbee-02f9e1bf7b46` and scope `https://graph.microsoft.com/.default`.

That client cannot request a tenant-specific scope list (AADSTS65002). `.default` returns whatever delegated permissions the Azure CLI public client already has in the tenant. If write permissions were consented earlier, they are in the token. The script still only sends GET requests. For a review that requires a read-only token, use `-ClientId` and grant only the twelve permissions.

### 4.4 App-only certificate

Certificate sign-in is the client-credentials flow. That flow can only request `https://graph.microsoft.com/.default`. The access token then contains every *application* permission already granted to the app. Grant only the twelve read permissions, as application permissions, and do not also grant write application permissions.

`-TenantId` is required. The public client cannot use a certificate.

### 4.5 How missing permissions are handled

- Missing scopes are listed on `Metadata.MissingGraphPermissions`.
- Collection continues.
- Affected fields are `not collected` with a reason. They are not stored as zero.
- Consent is checked with GET calls. If consent is missing, the script prints an admin-consent URL and does not create the grant.

### 4.6 Customer app setup

Delegated (a person signs in):

1. Entra admin center, **App registrations**, **New registration**. Accounts in this directory only. No redirect URI.
2. Copy the application (client) ID and the directory (tenant) ID.
3. **Authentication**: set **Allow public client flows** to **Yes**.
4. **API permissions**, Microsoft Graph, **delegated**: add the twelve permissions in section 4.1, including `SharePointTenantSettings.Read.All` and `RoleManagement.Read.Directory`. Do not add write permissions.
5. **Grant admin consent**.
6. Run `pwsh -File .\AI-Ready\m365-ai-ready-export.ps1 -ClientId '<application-id>' -TenantId '<tenant-id>'`.

App-only (certificate, no signed-in user):

1. Same app registration. Leave public client flows **off**.
2. Upload the certificate under **Certificates & secrets**.
3. **API permissions**, Microsoft Graph, **application**: the same twelve permissions. Grant admin consent. Do not add write application permissions.
4. Run with `-ClientId`, `-TenantId`, and `-GraphCertificateThumbprint` or `-GraphCertificatePath`. For a PFX, put the password in an environment variable and pass that variable's name to `-GraphCertificatePasswordEnvironmentVariable`.

## 5. Authentication flow

1. Connection checks for optional modules.
2. Graph token.
3. Optional Exchange, Purview, and Teams connections. SharePoint PnP runs in a child process later.
4. Scope validation against the twelve read permissions.
5. Collectors.
6. Summary sections.
7. JSON file.
8. Disconnect local sessions.

Graph token paths:

- **DeviceCode.** Default, or a custom app without a certificate. Custom apps request the twelve delegated permissions. The public client requests `.default`.
- **AppOnlyCertificate.** `-GraphCertificateThumbprint` or `-GraphCertificatePath`. Scope is `.default`.
- **ExistingSession.** An existing `Connect-MgGraph` session is reused when it is app-only, when the script is non-interactive, or when its token is still valid and the script is not requesting `.default`.

`-NonInteractive` and `-Headless` will not start device code. They need a certificate or an existing session.

## 6. What each collector gathers

Skipped collectors are not called. Their JSON section is `Status: skipped`.

### 6.1 Core collectors

| Section | What it stores | Calls |
| --- | --- | --- |
| `Metadata` | Tenant name, tenant ID, default domain, country, script version, time, executing admin, permissions, auth mode, user counts | `GET /v1.0/organization`. `GET /v1.0/users` (`id`, `userPrincipalName`, `userType`, `accountEnabled`, `assignedPlans`, `mail`). Counts are stored, not user rows. |
| `Licensing` | SKUs, Copilot SKU presence, enabled members with Exchange, SharePoint, Teams, and Office plans | `GET /v1.0/subscribedSkus`. Cached `GET /v1.0/users`. |
| `Identity` | MFA registration and capability, passwordless, phishing-resistant coverage for enabled members, guests, stale sign-ins (90 days), activated admin role counts, security defaults | `GET /v1.0/reports/authenticationMethods/userRegistrationDetails`. `GET /v1.0/reports/authenticationMethods/usersRegisteredByFeature`. `GET /v1.0/directoryRoles`. `GET /v1.0/directoryRoles/{id}/members`. `GET /v1.0/users` with `signInActivity`. `GET /v1.0/policies/identitySecurityDefaultsEnforcementPolicy`. |
| `ConditionalAccess` | Policy counts and flags for MFA, legacy-auth block heuristic, compliant device, sign-in risk, and exclusions. User exception lists are not stored. | `GET /v1.0/identity/conditionalAccess/policies` |
| `DataGovernance` | Label counts, and DLP and retention policy summaries (name, enabled, mode, state, workloads) | `GET /v1.0/informationProtection/policy/labels`. Purview: `Get-Label`, `Get-LabelPolicy`, `Get-AutoSensitivityLabelPolicy`, `Get-DlpCompliancePolicy`, `Get-RetentionCompliancePolicy`. |
| `SharePointOneDrive` | Tenant sharing, default link type, and one row per site (URL, quota, used storage, sharing capability, anyone-link flag, last modified). Full inventory unless `-IncludeSampling`. `RestrictedSearchEnabled` stays `not collected` because `Get-PnPTenant` does not return `RestrictedSharePointSearch`. | `Get-PnPTenant`. `Get-PnPTenantSite -IncludeOneDriveSites`. Fallback only: `GET /v1.0/admin/sharepoint/settings`. |
| `Exchange` | Mailbox counts, archive, litigation hold. If Exchange is down, a mail-address count from Graph users. | `Get-EXOMailbox`. Fallback uses the cached user query. |
| `Teams` | Team counts (total, private, public, stale after 180 days) and meeting recording or transcription when a Teams session exists. Team names are not stored. | `GET /v1.0/groups` filtered to teams. `Get-CsTeamsMeetingPolicy`. |
| `SearchIndex` | External connection count and how many look ready | `GET /v1.0/external/connections` |
| `Apps` | Whether the Microsoft 365 Apps user-count report returned rows | `GET /v1.0/reports/getM365AppUserCounts(period='D30')` |
| `SecureScore` | Current score, short history, the 10 largest control gaps (each with `GapClassification` and `AddressedState`), control-profile summary. Full profiles only with `-IncludeDetailedData`. | `GET /v1.0/security/secureScores`. `GET /v1.0/security/secureScoreControlProfiles`. |
| `AdoptionSignals` | 30-day Office 365 active users by workload, and a Copilot active-user count. Per-user report rows are not stored. | `GET /v1.0/reports/getOffice365ServicesUserCounts(period='D30')`. Copilot detail and summary reports on `v1.0/copilot/reports`, `beta/copilot/reports`, and `beta/reports`, period `D30`. |

Secure Score control state follows `Analysis/Secure Score/o365-secure-score-extract.ps1`. Only the newest `controlStateUpdates` entry counts, by `updatedDateTime`. `Ignored`, `ThirdParty`, and `Reviewed` are addressed. `Default`, or no state, is open, so a control set back to `Default` is open again. The legacy names `completed`, `riskAccepted`, and `alternativeMitigation` still count as addressed. A scored control is `open` (points available, not addressed), `addressed-with-points-remaining`, or `fully-achieved`. Profiles with no entry in the latest `controlScores` are not applicable. `OpenProfiles` counts open controls only. The top-gap lists also hold addressed controls that still have points, so check `GapClassification`.

### 6.2 Advanced collectors

These do more than "compute additional posture signals." Three of them call Graph. Five only reshape earlier sections.

#### IdentityAccessAdvanced

From `Identity`, plus PIM. Stores admin-role object count, MFA and passwordless counts, enabled-member MFA percent, phishing-resistant coverage, eligible assignment count, privileged eligible count, permanent privileged assignment count, and active assignment-schedule count.

Extra Graph calls:

- `GET /v1.0/reports/authenticationMethods/userRegistrationDetails` (only if Identity did not already return phishing-resistant coverage)
- `GET /v1.0/roleManagement/directory/roleEligibilitySchedules`
- `GET /v1.0/roleManagement/directory/roleAssignmentSchedules`
- `GET /v1.0/roleManagement/directory/roleAssignments`

`RoleManagement.Read.Directory` covers both schedule calls. The consent check also accepts `RoleEligibilitySchedule.Read.Directory` together with `RoleAssignmentSchedule.Read.Directory`, or `RoleManagement.Read.All`, or `RoleManagement.ReadWrite.Directory`. `Directory.Read.All` still covers `Group.Read.All` and `Organization.Read.All`. A tenant without Entra ID P2 is reported as not collected, not as "PIM is off."

#### DataProtectionAdvanced

No extra calls. Counts published labels, label policies, enforced DLP policies, and enabled retention policies from `DataGovernance`.

Always `not collected`: `eDiscoverySignal`, `InsiderRiskSignal`.

#### SharePointExposureAdvanced

No extra calls. From the site list already collected: number of sites, sites that allow external sharing, sites whose sharing capability allows anyone links, and sites with no content change for 180 days. If `-IncludeSampling` truncated the list, the counts follow that sample. Otherwise they follow every listed site, including OneDrive.

Always `not collected`: `UnlabeledContentSignal`. Anyone-link *counters* (`SampledAnyoneLinkCount` and the related fields) stay `not collected` unless the PnP site object happens to expose them. Standard `Get-PnPTenantSite` output usually does not. That is not the same thing as sampling the site list.

#### TeamsAdvanced

No extra calls. Copies total, public, and stale team counts from `Teams`.

Always `not collected`: `GuestAccessPolicySignal`, `ExternalAccessPolicySignal`, `OwnerlessTeamsSignal`.

#### SearchSemanticAdvanced

No extra calls. Copies connector counts from `SearchIndex`.

Always `not collected`: `SharePointIndexabilitySignal`. `SearchIndex.RestrictedSearchEnabled` and `SearchIndex.SearchSchemaCustomization` are also placeholders. `SharePointOneDrive.RestrictedSearchEnabled` and `ReadinessFlags.RestrictedSearchEnabled` stay `not collected` because `Get-PnPTenant` does not return `RestrictedSharePointSearch`.

#### EndpointAppAdvanced

Managed device count, compliant count, Windows count, compliance percent, and whether the Microsoft 365 Apps report returned rows.

Graph:

- `GET /v1.0/deviceManagement/managedDevices` with `$select=id,complianceState,operatingSystem`
- `GET /v1.0/reports/getM365AppUserCounts(period='D30')`

Always `not collected`: `BrowserReadinessSignal`. `Apps.BrowserSignals` and `Apps.EndpointSignals` are the same kind of placeholder on the core Apps section.

#### AdoptionAdvanced

No new endpoint family. Office 365 services user counts and Copilot counts for `D7`, `D30`, and `D90`, using the same URLs as `AdoptionSignals`.

#### AppGovernanceAdvanced

Service principal count, delegated OAuth grant count, grants whose scope contains `Mail.ReadWrite`, `Files.ReadWrite.All`, `Sites.FullControl.All`, or `Directory.ReadWrite.All`, and Microsoft Graph application permissions in a slightly wider high-privilege set (those four, plus `Mail.Send`, `Files.Read.All`, and `Sites.ReadWrite.All`). Principal display names are not written.

Graph:

- `GET /v1.0/servicePrincipals`
- `GET /v1.0/oauth2PermissionGrants`
- `GET /v1.0/servicePrincipals` filtered to the Microsoft Graph service principal, including `appRoles`
- `GET /v1.0/servicePrincipals/{id}/appRoleAssignedTo`

Always `not collected`: `StaleGrantSignal`, `OwnerlessAppSignal`.

### 6.3 Summary sections

Always run, even with `-CoreOnly`:

- `ReadinessFlags` from the collected sections.
- `ReadinessEvidence` domain scores and `OverallScore`.
- `Recommendations` with `TopRisks`, `QuickWins`, and `OverallReadiness`.
- `PrerequisitesAndGaps` walks every `not collected` field and groups the cause (missing permission, missing module, session down, empty endpoint, licensing, or other).

`OverallScore` omits `not collected` inputs. A skipped advanced collector leaves those inputs out of the average, so a `-CoreOnly` score is not comparable to a full run. On one tenant a full run scored 42 and a `-CoreOnly` run scored 30.36. Compare scores only between runs with the same collector set, and use a full run for the baseline or any score you show a customer. `-Anonymize` and `-SiteCountsOnly` do not change the score. See [Comparing scores](#comparing-scores).

`CollectorTimings` is kept only with `-IncludeDiagnostics`. `Errors` records collector failures without stopping the run.

## 7. Personal data in the file

Written by default:

- `Metadata.ExecutingAdmin` (the signed-in user, or the app name and client id for app-only).
- SharePoint and OneDrive site URLs. OneDrive URLs contain the user name (`/personal/`).
- Tenant name, tenant ID, and default domain.
- Label names and DLP or retention policy names, when Purview returned them.
- Secure Score control titles and remediation text.

Not written: mailbox contents, files, chats, per-user usage-report rows, team display names, user principal names from the user query (other than the executing admin), and OAuth principal display names.

`-Anonymize` hashes the executing admin (`admin:sha256:` plus 16 hex characters) and site URLs (`sharepoint-url:sha256:` or `onedrive-url:sha256:`). The same value hashes the same way on a later run. Tenant name, tenant ID, and default domain stay. Label names, policy names, and Secure Score text stay.

`-SiteCountsOnly` drops `SharePointOneDrive.Sites` and records how many rows were omitted. Counts already computed stay. `Metadata.Anonymized` and `Metadata.SiteInventoryDetail` (`full` or `counts-only`) record the choice. `-Anonymize` and `-SiteCountsOnly` do not change the score. Both run after scoring, on the file that is written.

## 8. Output

One local JSON file. Nothing is uploaded.

Top-level keys:

- `Metadata`, `Licensing`, `Identity`, `ConditionalAccess`, `DataGovernance`, `SharePointOneDrive`, `Exchange`, `Teams`, `SearchIndex`, `Apps`, `SecureScore`, `AdoptionSignals`
- `IdentityAccessAdvanced`, `DataProtectionAdvanced`, `SharePointExposureAdvanced`, `TeamsAdvanced`, `SearchSemanticAdvanced`, `EndpointAppAdvanced`, `AdoptionAdvanced`, `AppGovernanceAdvanced`
- `ReadinessFlags`, `ReadinessEvidence`, `Recommendations`, `PrerequisitesAndGaps`
- `CollectorTimings` (only with `-IncludeDiagnostics`), `Errors`

`Metadata` also includes `ScriptVersion`, `SkippedCollectors`, `CollectorSelection`, `Anonymized`, and `SiteInventoryDetail`.

`not collected` means unknown, not compliant. `skipped` means a switch turned the collector off. `partial` means some fields were collected and some were not.

Exit codes: `0` finished (collector errors do not change this unless `-FailOnCollectorError`), `1` fatal, `2` nothing was processed and at least one collector failed, `3` `-FailOnCollectorError` and at least one collector failed after some sections were processed.

## 9. Examples

Default public client. Full site inventory. All collectors.

```powershell
pwsh -File .\AI-Ready\m365-ai-ready-export.ps1
```

Customer app, delegated, core collectors only, hashed admin and site URLs, no per-site rows.

```powershell
pwsh -File .\AI-Ready\m365-ai-ready-export.ps1 `
  -ClientId '<application-id>' `
  -TenantId '<tenant-id>' `
  -CoreOnly `
  -Anonymize `
  -SiteCountsOnly `
  -OutputPath .\AIReadiness.json
```

App-only certificate. Skip two advanced collectors.

```powershell
$env:GRAPH_CERT_PASSWORD = '<pfx-password>'
pwsh -File .\AI-Ready\m365-ai-ready-export.ps1 `
  -ClientId '<application-id>' `
  -TenantId '<tenant-id>' `
  -GraphCertificatePath .\app.pfx `
  -GraphCertificatePasswordEnvironmentVariable GRAPH_CERT_PASSWORD `
  -ExcludeCollector AppGovernanceAdvanced,EndpointAppAdvanced
```

Sample sites, and preview the path without writing the file.

```powershell
pwsh -File .\AI-Ready\m365-ai-ready-export.ps1 -IncludeSampling -SampleSize 500 -WhatIf
```

Reuse a session that was already opened with `Connect-MgGraph`.

```powershell
.\AI-Ready\m365-ai-ready-export.ps1 -NonInteractive -TenantId '<tenant-id>'
```

## 10. Operational checklist

Before:

- PowerShell 7 or later.
- Decide default client versus `-ClientId`. For a security review, use `-ClientId` and the twelve read permissions.
- For unattended runs, use a certificate and `-Headless`. Confirm the app's application permissions are only the read list, because `.default` returns all of them.
- Decide whether the JSON may contain site URLs and the operator account. If not, add `-Anonymize` and possibly `-SiteCountsOnly`.
- `-CoreOnly` is the smaller pass. It still lists sites when PnP is available. Its `OverallScore` is not comparable to a full run. Compare scores only between runs with the same collector set, and use a full run for the baseline or any score you show a customer. See [Comparing scores](#comparing-scores).

During:

- Complete device code if you are on the delegated path.
- A yellow line naming skipped collectors is expected when `-CoreOnly` or `-ExcludeCollector` is set.
- Warnings about `.default` are expected on the public client. They are the reason to switch to `-ClientId`.

After:

- Open the JSON locally. It was not uploaded.
- Read `Metadata.ScriptVersion`, `Metadata.MissingGraphPermissions`, `Metadata.SkippedCollectors`, and `Errors` before the score.
- Treat a `-CoreOnly` score as its own series. `not collected` inputs are omitted from `OverallScore`, so that number is not comparable to a full run. On one tenant a full run scored 42 and a `-CoreOnly` run scored 30.36. `-Anonymize` and `-SiteCountsOnly` do not change the score.
- Treat `not collected` as unknown.
- Use `Recommendations` as the agenda for the customer conversation, not as a list of mistakes.

## 11. Troubleshooting

### MissingGraphPermissions is not empty

The token does not include one or more of the twelve read permissions. On the public client, an admin must have already consented those delegated permissions to client `04b07795-8ddb-461a-bbee-02f9e1bf7b46`, or you rerun with `-ClientId`. On a custom app, grant the delegated or application permissions and admin consent, then rerun.

### Section status is skipped

A switch excluded it. The reason names `-CoreOnly`, `-IncludeCollector`, or `-ExcludeCollector`. That is not a permission failure.

### Section status is not collected

Missing permission, missing module, or the service session did not connect. Read the section `Reason`. If `SharePointTenantSettings.Read.All` and `RoleManagement.Read.Directory` are already granted, a `not collected` SharePoint settings fallback or PIM schedule is a consent, license, or connector gap. PIM schedules still need Entra ID P2. Site rows still need PnP.

### SharePoint sites look like a sample

They are a sample only when the command included `-IncludeSampling` and `Truncated` is true. Otherwise the list is every site PnP returned, including OneDrive. `-SiteCountsOnly` removes the rows after the counts are computed.

### GrantedScopes is not collected

Some sessions do not expose scopes on the Graph context. The script also reads `scp` and `roles` from the access token when it can see the token.

## 12. For reviewers and MSPs

- The script's own requests are reads. The default public-client token can still *contain* write permissions that were consented earlier. `-ClientId` with the twelve permissions is the review path.
- App-only is as broad as the application permissions on the registration. `.default` does not trim them.
- No email, file, or chat content is read. Site URLs and the executing admin are the personal data in the file. `-Anonymize` and `-SiteCountsOnly` cover those.
- `SharePointTenantSettings.Read.All` and `RoleManagement.Read.Directory` are in the customer app list. With them granted, the SharePoint settings fallback and the PIM schedule counts are in scope. A later `not collected` is a missing consent, a tenant without Entra ID P2, or a non-Graph connector.
- `foundational` and the recommendation sentences are discussion prompts. They are not a finding that a previous control choice was wrong.
- A `-CoreOnly` `OverallScore` is not comparable to a full run. Skipped advanced collectors leave their score inputs `not collected`, and those inputs are omitted from the average. On one tenant a full run scored 42 and a `-CoreOnly` run scored 30.36. Compare scores only between runs with the same collector set: full with full, `-CoreOnly` with `-CoreOnly`, or the same `-IncludeCollector` and `-ExcludeCollector` choices. Use a full run for the baseline and for any score you show a customer. `-Anonymize` and `-SiteCountsOnly` do not change the score. See [Comparing scores](#comparing-scores).
- Version 1.4 added `-ClientId`, collector selection, and anonymizing. Version 1.5 adds the two read permissions above. Version 1.5.1 treats the two PIM schedule read permissions as covering `RoleManagement.Read.Directory`, and leaves a field's `MissingGraphPermissions` empty unless that field is waiting on a Graph consent. Check `Metadata.ScriptVersion`.
- Offline tests need PowerShell 7 and Pester 5, not a tenant. `Invoke-Pester -Path ./tests/m365-ai-ready-export.SecureScoreState.Tests.ps1` runs the 26 Secure Score control-state tests. `pwsh -NoProfile -File ./tests/m365-ai-ready-export.Tests.ps1` runs the 38 collector tests.
