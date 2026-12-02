# AI Prompt Report (`ai-prompt-report.ps1`)

Version 1.6.0. Read-only report of prompts people typed into Microsoft 365 Copilot and related AI apps.

Script: [`ai-prompt-report.ps1`](https://github.com/directorcia/Office365/blob/master/ai-prompt-report.ps1)

Wiki: [AI Prompt Report](https://github.com/directorcia/Office365/wiki/AI-Prompt-Report)

## Overview

Microsoft Purview DSPM for AI includes an Activity explorer that shows Copilot prompts. That explorer has no public API, so it cannot be queried or exported by a script. This report reads the same prompt and response store those views are built on: the Microsoft Graph AI Interaction History export,

`GET /v1.0/copilot/users/{id}/interactionHistory/getAllEnterpriseInteractions`

([API reference](https://learn.microsoft.com/en-us/graph/api/aiinteractionhistory-getallenterpriseinteractions)).

By default the script tries to obtain verbatim prompt text:

1. If you did not pass a certificate or client secret, and there is no app-only session that already has `AiEnterpriseInteraction.Read.All`, it searches for an existing app and a local certificate. It does not ask whether to search. The search is read-only.
2. When one or more apps are ready, it uses the least-privileged one that is not flagged high-privilege, disconnects any delegated session, connects app-only, and continues in the same run. A high-privilege app is used only if you confirm it. The console names the app and why it was chosen.
3. Lists users who have a Microsoft 365 Copilot licence (one directory call, not a Purview search).
4. Pulls each user's interactions in parallel on PowerShell 7, with a server-side `createdDateTime` filter, `$top=100` paging, and Retry-After handling plus jitter when Graph returns HTTP 429.
5. Writes an HTML dashboard, a JSON file, a prompts-only CSV, and a prompts-only text file.

If nothing usable is found, it prints the discovery result and the ACTION NEEDED notice, then asks `Continue without prompt text?` (default No). `-NoAutoDiscover` restores the version 1.5.0 question before the search. `-SkipInteractionHistory` skips the search. A non-interactive host that would need an interactive sign-in for the search stops (exit 1) and does not write a metadata-only report.

A normal run is seconds to a couple of minutes. Older versions waited for a Purview audit-log query to finish (often 5 to 45 minutes) before they knew which users to ask. That search is now opt-in (`-IncludePurviewAudit`) and, when you turn it on, runs in the background while prompts are downloaded.

### What you get back

From Graph interaction history (the default):

- The verbatim user prompt.
- When the prompt was created.
- The user (id, UPN, display name when the directory lookup succeeds).
- The Copilot app or host (Teams, Word, Outlook, BizChat, and the other hosts the API returns).
- The AI response text, only when you pass `-IncludeResponses`.

From Purview unified audit, only when `-IncludePurviewAudit` is used (or implied; see below):

- Compliance metadata that the audit record stores and the interaction API does not: accessed SharePoint and OneDrive files, sensitivity labels, public web search, jailbreak and XPIA flags, and policy-block flags.
- Activity for AI apps that never write interaction history, including connected and third-party AI apps and Copilot Studio agents. Those rows are metadata. The interaction API does not return Copilot Studio agent conversation text.

Purview audit records do not contain the verbatim prompt string. The script correlates an audit record with an interaction-history prompt for the same user when the times are close, and labels the row `PurviewAndInteractionHistory`, `InteractionHistoryOnly`, or `PurviewAuditOnly`.

## Requirements

### PowerShell

- PowerShell 7 or newer is recommended. Parallel download uses `ForEach-Object -Parallel`.
- Windows PowerShell 5.1 is accepted by `#requires -Version 5.1` and runs the same queries one user at a time. **5.1 has not been tested** with version 1.6.0. `-ThrottleLimit` is ignored there. `-MaskInput` (used in the printed PFX password hint) is PowerShell 7 only; the 5.1 alternative is described with that hint.
- Module `Microsoft.Graph.Authentication` (`Connect-MgGraph`, `Invoke-MgGraphRequest`, `Get-MgContext`, `Disconnect-MgGraph`).

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
```

The CSV and text export need the Australia/Sydney time zone (`Australia/Sydney` or `AUS Eastern Standard Time`). The script stops if neither id is present on the computer.

### Licensing

Every user you want prompt text for needs a Microsoft 365 Copilot licence that includes the **Microsoft Copilot with Graph-grounded chat** service plan. Users without it are skipped. Graph answers those calls with HTTP 403, 404, or 412 and wording such as "does not have a valid Copilot license" or "no mailbox". That is a licensing result, not a missing app permission.

The API is available in the global cloud and in US Government (L4 and L5 / DoD). It is not available in the China cloud operated by 21Vianet. Pass `-Environment Global`, `USGov`, or `USGovDoD` to match the tenant. The default is `Global`.

### Application permission for prompt text

`AiEnterpriseInteraction.Read.All` is an **application** permission. Delegated (signed-in user) access is **not supported** for `getAllEnterpriseInteractions`. An interactive `Connect-MgGraph` without a certificate or secret cannot read prompt text. Use an app registration and a certificate or client secret.

Reference: [getAllEnterpriseInteractions](https://learn.microsoft.com/en-us/graph/api/aiinteractionhistory-getallenterpriseinteractions).

| Permission | Type | When |
| --- | --- | --- |
| `AiEnterpriseInteraction.Read.All` | Application only | Required for verbatim prompts and responses. |
| `User.Read.All` | Application | List users and resolve display names. Skip this by passing `-UserPrincipalName`. |
| `LicenseAssignment.Read.All` | Application | Select Copilot-licensed users. If that role is not offered, the script uses `Organization.Read.All`. |
| `AuditLogsQuery.Read.All` | Delegated or application | Only for Purview audit (`-IncludePurviewAudit`, or a switch that implies it). |
| `InformationProtectionPolicy.Read.All` | Application | Optional. Resolves sensitivity-label GUIDs when audit results are collected. |

`-CreateApp` asks an admin to sign in with the delegated scopes `Application.ReadWrite.All` and `AppRoleAssignment.ReadWrite.All` so it can create the app and grant the application roles above. The report itself then runs as that app, not as the admin.

### Limitations

- **No Copilot Studio agent conversations.** `getAllEnterpriseInteractions` does not return interactions from agents created in Copilot Studio. Use `-IncludePurviewAudit` for agent metadata (app, user, message ids, files, labels, risk flags). The prompt string for those agent turns is not in the audit record.
- **Retention.** The script can ask for 1 to 180 days (`-Days`, or `-StartDate` / `-EndDate`). It only receives interactions the interaction history service still holds. A Purview retention policy on Microsoft Copilot experiences can delete prompts before that window ends, and the set of interactions returned also depends on which Copilot experiences in the tenant write to the service. An empty file is not always a script failure. See [Learn about retention for Copilot and AI apps](https://learn.microsoft.com/en-us/purview/retention-policies-copilot).
- **Throttling.** Microsoft allows 30 requests per second per app per tenant for this API. The script defaults to 8 parallel requests and recommends staying between 8 and 12. The parameter ceiling is 30 (`-ThrottleLimit`). HTTP 429 responses are retried using the `Retry-After` header plus jitter.
- **Directory cap.** When users are discovered from the directory rather than `-UserPrincipalName`, at most `-MaxUsers` accounts are queried (default 500, maximum 10000).
- **Finding an existing app is the default.** If you do not supply a certificate or secret, the script searches for one that already has the right permissions and a certificate on this computer. See [Find an app you already have](#find-an-app-you-already-have).
- **Existing output files are not overwritten.** If the HTML, JSON, CSV, or TXT path already exists, the script stops before it calls Graph.

## Setup

Prompt text needs an app registration. Before you create one, check whether you already have one that can be used:

### Find an app you already have

A normal report runs this scan automatically when it cannot already read prompt text. It does not ask "run discovery?" first. Run only the scan with `-DiscoverApp` (that form still stops afterwards unless you accept a result-A app).

```powershell
.\ai-prompt-report.ps1 -Days 7
.\ai-prompt-report.ps1 -DiscoverApp -CertificateSearchPath 'Default'
.\ai-prompt-report.ps1 -DiscoverApp -TenantId 'contoso.onmicrosoft.com' -CertificateSearchPath 'D:\certs','.\secmon'
.\ai-prompt-report.ps1 -Days 7 -NoAutoDiscover
```

The automatic search looks in `Cert:\CurrentUser\My`, `Cert:\LocalMachine\My`, and the folder that contains the script. Pass `-CertificateSearchPath` to add other folders. `Default` still means `~/.local/share` and the current folder on Linux and macOS, and the script folder is included unless you name a specific folder.

It signs in read-only only when the current session cannot list app registrations. `-UseDeviceCode` is honoured for that sign-in. A non-interactive host (redirected input, `-Confirm:$false`, or no console) still searches when the current session can read app registrations, or when you pass `-UseDeviceCode`. If the search needs an interactive sign-in that cannot happen, the script stops with exit code 1 and does not write a metadata-only report. `-SkipInteractionHistory` skips the search and allows a Purview metadata report. `-NoAutoDiscover` restores the version 1.5.0 question.

**Discovery is read-only. It never changes the tenant.** `-CreateApp`, `-GrantMissingPermissions`, and `-AddCertificateToApp` are not started by the automatic search. Each of those stays a separate command, with `-WhatIf` and a typed `YES` on a real run. It does this:

1. **Signs in read-only.** It reuses an existing Graph session that holds `Application.Read.All` (or `Directory.Read.All`). Otherwise it signs you in interactively (add `-UseDeviceCode` on a machine with no browser) asking only for `Application.Read.All`. Any account that can read app registrations works, for example Global Reader or Application Administrator. The discovery session is disconnected afterwards.
2. **Finds certificates on this computer** that are valid today and have a private key:
   - Windows: `Cert:\CurrentUser\My` and `Cert:\LocalMachine\My`.
   - Any OS: `.pfx`, `.cer` and `.pem` files in the script folder (when you do not name a specific folder) and in each `-CertificateSearchPath` folder. `Default` means `~/.local/share` and the current folder.
   - A password-protected `.pfx` is **never opened during the scan** and you are not asked for passwords per file. It is matched through a public `.cer` or `.pem` with the same name beside it, or a file name that is the 40-character thumbprint. The password is asked for once (masked, never displayed) only after you pick an app that needs that file. `AIPROMPT_PFX_PASSWORD` is used if set.
3. **Reads the tenant's app registrations and service principals** (paged, only the fields needed) and the Microsoft Graph application roles each one has been granted, in one call (`appRoleAssignedTo`), falling back to one call per service principal. Apps registered in another tenant are not listed.
4. **Checks the roles the report needs**: `AiEnterpriseInteraction.Read.All` (required), `User.Read.All` and `LicenseAssignment.Read.All`; plus `AuditLogsQuery.Read.All` and `InformationProtectionPolicy.Read.All` with `-IncludePurviewAudit`. `Directory.Read.All` (or a broader directory role) counts as covering the user and licence roles, the same as the script's own permission check.
5. **Matches each app's registered certificates** (by thumbprint, not expired) to the certificates found.

It then reports one of four results:

| Result | Meaning | What you get |
| --- | --- | --- |
| **A** | An app has every prompt role and a certificate you hold. | A table and the best pick. On a normal run the least-privileged ready app that is not flagged high-privilege is used immediately and the report continues. A high-privilege app is not used unless you confirm it (default No). Explicit `-DiscoverApp` still asks, and stops if you decline. |
| **C** | An app has every prompt role, but its certificate is not on this computer. Listed first, ahead of B. | The app, labelled ready - certificate not on this machine, with hints to import the PFX into `Cert:\CurrentUser\My`, pass `-CertificatePath`, or run `-AddCertificateToApp -AppId <id>`. |
| **B** | No app is prompt-ready. An app that uses a certificate you hold is missing roles, or the roles are configured and only admin consent is missing. Secondary when C also exists. | A ranked table, a recommended app, and either the roles to add or the consent-only fix. |
| **D** | Nothing is usable. | `-CreateApp` guidance (Option A below). |

C and B can appear together. C is the lead. B is labelled a secondary option.

**Configured, consent pending.** The Roles column counts granted roles. An app whose `requiredResourceAccess` lists the roles, but which has no admin consent, used to show `0/3` and disappear when this computer had no certificate for it. It now stays in the list, for example `0/3 granted (3 configured, consent pending)`, even with no local certificate. Consent-only apps rank above apps that need new roles. The fix is `-GrantMissingPermissions -AppId <id>`, or Entra portal > App registrations > API permissions > Grant admin consent.

**How apps are ranked in B.** Consent-only apps first, then fewest missing roles. Apps that look read-only (names containing `ReadOnly`, `Report`, `Monitor`, `Audit`, `Maester`, `Assess` or `Insight`) rank higher. Disabled service principals rank last. **Apps that already hold write or high-privilege roles (`ReadWrite`, `FullControl`, `.Send`, `.Manage`, `PrivilegedAccess`, `AppRoleAssignment`, `.Delete`) are ranked last and flagged**, because adding a read permission to a privileged app widens what anyone holding its certificate can do. A dedicated read-only app (`-CreateApp`) is usually the safer choice.

With `-IncludePurviewAudit`, discovery scores the prompt-text roles first (`AiEnterpriseInteraction.Read.All`, `User.Read.All`, `LicenseAssignment.Read.All`). `Directory.Read.All` already covers the user and licence roles. The audit roles are optional extras, so an app that can already read prompt text is not hidden behind an app that only has the audit roles.

An explicit `-DiscoverApp` stops after discovery unless you accept a result-A app, in which case the report continues as that app. A normal run does not stop when a safe result-A app exists: that app is connected and the report continues. The console prints the application name, the client id, and why it was chosen (read-only name, privilege weight, certificate lifetime). High-privilege apps are listed and skipped unless you answer yes. The JSON, HTML, and summary record `appSelection` as `Supplied`, `AutoDiscovered`, `ReusedSession`, or `Delegated`. Certificate passwords and client secrets are never printed.

### Modify an existing app

Both modes below change the tenant, so they are explicit, separate runs. Neither runs during discovery. Each needs `-AppId`, supports `-WhatIf` (a preview with **no sign-in and no change**), shows the exact change after sign-in, and needs you to type `YES` (skipped by `-Confirm:$false`).

**Add the missing permissions** (outcome B):

```powershell
.\ai-prompt-report.ps1 -GrantMissingPermissions -AppId '<application (client) id>' -TenantId 'contoso.onmicrosoft.com' -WhatIf
.\ai-prompt-report.ps1 -GrantMissingPermissions -AppId '<application (client) id>' -TenantId 'contoso.onmicrosoft.com'
```

- Sign in as an admin. Scopes requested: `AppRoleAssignment.ReadWrite.All` and `Application.ReadWrite.All`. Rights needed: Global Administrator, or Privileged Role Administrator with Application Administrator.
- The plan lists each role as `[=]` already granted or `[+]` to add. Only missing roles are added. Nothing is removed. Other APIs' permissions on the app are preserved.
- It adds the roles to the app's requested permissions and grants admin consent (an app role assignment). A missing service principal is created. The result is read back and verified. When the roles are already configured and only consent is missing, the same command grants consent and does not add duplicate permissions.
- Idempotent: running it again changes nothing. Add `-IncludePurviewAudit` to include the audit roles.
- Wait 1 to 5 minutes before running the report.

**Add a certificate to an app that has the roles but no local certificate** (outcome C):

```powershell
.\ai-prompt-report.ps1 -AddCertificateToApp -AppId '<application (client) id>' -TenantId 'contoso.onmicrosoft.com' -WhatIf
.\ai-prompt-report.ps1 -AddCertificateToApp -AppId '<application (client) id>' -TenantId 'contoso.onmicrosoft.com'
```

- Sign in as an admin who can update the app (Application Administrator, Cloud Application Administrator, or the app's owner), with scope `Application.ReadWrite.All`.
- You type the new `.pfx` password twice at a masked prompt (8 or more characters). It is never displayed or stored. The `.pfx` and `.cer` are written beside the script (or to `-CertificateOutputPath`); existing files are never overwritten.
- A new self-signed RSA 2048 certificate valid for two years is **appended** to the app. Existing certificates and secrets stay. The script reads the app back and confirms every old key is still there.
- It prints the report command that uses the new certificate.

If you would rather do it by hand, the Entra admin center has both: **App registrations**, pick the app, then **API permissions** (Add a permission, Microsoft Graph, Application permissions, Grant admin consent) or **Certificates & secrets** (Upload certificate). The discovery output prints direct links.

### Create a new app

If nothing existing fits (outcome D), or you want a dedicated read-only app, use one of the two options below.

#### Option A: `-CreateApp`

One-off setup. Nothing else runs: no report is written. The script creates or reuses an Entra app and service principal, creates a self-signed certificate, uploads the public key, and grants admin consent for the application permissions.

**This path has not been run against a live tenant.** Only `-WhatIf` has been exercised. Review the preview, then run it in a tenant where you can delete the app if needed.

Preview, with no sign-in and no changes:

```powershell
.\ai-prompt-report.ps1 -CreateApp -WhatIf
```

The preview prints the app name (`CIAOPS-AIPromptReport-ReadOnly` unless you pass `-AppName`), the sign-in scopes, the `.pfx` and `.cer` paths, and the Graph application permissions it intends to grant. `-WhatIf` stops there.

A real run:

```powershell
.\ai-prompt-report.ps1 -CreateApp -AppName 'Contoso-AIPromptReport'
```

What happens:

1. You sign in as an admin in the browser. On a machine with no browser, add `-UseDeviceCode`. Pass `-TenantId` when the account can reach more than one tenant. The admin needs rights to create applications and to grant Microsoft Graph application permissions, for example Global Administrator, or Privileged Role Administrator together with Application Administrator.
2. The script looks up an existing app of the same display name, its service principal, any certificate already registered, and any roles already granted. An existing app is reused. If more than one app has that name, it stops and asks you to pass a different `-AppName`.
3. Before it creates anything, it asks you to type `YES` (case-sensitive). Any other answer cancels and changes nothing. `-Confirm:$false` skips that prompt. Do that only when you already intend to create the app.
4. It creates the app (`signInAudience` `AzureADMyOrg`) and the service principal if they are missing.
5. It asks twice, at a masked prompt, for a password for the new `.pfx`. The password is never displayed, logged, or stored by the script. The two entries must match and must be at least 8 characters. The certificate is a 2048-bit RSA key, SHA-256, valid for 2 years. The private key is written to `-CertificateOutputPath` (default `<AppName>.pfx` next to the script) and the public key to the matching `.cer`. Existing files are not overwritten. On Linux and macOS the `.pfx` is set to mode `600`.
6. It uploads the public certificate and grants consent for `AiEnterpriseInteraction.Read.All`, `User.Read.All`, and `LicenseAssignment.Read.All`. Add `-IncludePurviewAudit` on the same `-CreateApp` command when you also want `AuditLogsQuery.Read.All` and `InformationProtectionPolicy.Read.All`.

When it finishes it prints the application (client) id, tenant id, certificate thumbprint, and a command line you can copy. Permissions can take 1 to 5 minutes to take effect. If the first report run is denied, wait and run it again.

Put the password in an environment variable. Do not put it on the command line or in shell history:

```powershell
$env:AIPROMPT_PFX_PASSWORD = Read-Host 'PFX password' -MaskInput
.\ai-prompt-report.ps1 -TenantId '<tenant id or contoso.onmicrosoft.com>' -ClientId '<application (client) id>' `
    -CertificatePath '.\Contoso-AIPromptReport.pfx' -CertificatePasswordEnvironmentVariable AIPROMPT_PFX_PASSWORD
```

`-MaskInput` is PowerShell 7. On Windows PowerShell 5.1, `Read-Host -AsSecureString` reads a masked password; assign the text to `$env:AIPROMPT_PFX_PASSWORD` in the session so it is never typed on the command line.

Running `-CreateApp` again with the same `-AppName` is safe. It reuses the app, the registered certificate, and roles that are already granted, and adds only what is missing.

#### Option B: create the app in the Entra admin center

1. Entra admin center, **App registrations**, **New registration**. Name it, and choose **Accounts in this organizational directory only**.
2. **Certificates & secrets**, **Certificates**, **Upload certificate**. Use a certificate whose private key you hold (a `.pfx`). You can also use a client secret and pass it through `-ClientSecretEnvironmentVariable`. A certificate is preferable.
3. **API permissions**, **Add a permission**, **Microsoft Graph**, **Application permissions**. Add:
   - `AiEnterpriseInteraction.Read.All`
   - `User.Read.All`
   - `LicenseAssignment.Read.All`
4. **Grant admin consent** for the tenant.
5. For Purview metadata, also add application permissions `AuditLogsQuery.Read.All` and `InformationProtectionPolicy.Read.All`, and grant consent again.

Delegated permissions for `AiEnterpriseInteraction.Read.All` are not offered for this API. Adding a delegated Graph permission does not make prompt export work.

### Connect with an app you already have

Certificate in the Windows certificate store (`CurrentUser\My` or `LocalMachine\My`):

```powershell
.\ai-prompt-report.ps1 -TenantId 'contoso.onmicrosoft.com' -ClientId '<application (client) id>' `
    -CertificateThumbprint '<thumbprint>' -Days 7 -NoLaunch
```

Certificate file:

```powershell
$env:AIPROMPT_PFX_PASSWORD = Read-Host 'PFX password' -MaskInput
.\ai-prompt-report.ps1 -TenantId 'contoso.onmicrosoft.com' -ClientId '<application (client) id>' `
    -CertificatePath '.\app.pfx' -CertificatePasswordEnvironmentVariable AIPROMPT_PFX_PASSWORD
```

Client secret, also via an environment variable rather than the command line:

```powershell
$env:AIPROMPT_CLIENT_SECRET = '<secret>'
.\ai-prompt-report.ps1 -TenantId 'contoso.onmicrosoft.com' -ClientId '<application (client) id>' `
    -ClientSecretEnvironmentVariable AIPROMPT_CLIENT_SECRET
```

If `Get-MgContext` already shows an app-only session that holds `AiEnterpriseInteraction.Read.All`, you can run the script with no `-ClientId`. It reuses that session.

## Execution

Run from the directory that contains the script, or pass a full path. Reports are written next to the script unless you set `-OutputDirectory`, `-HtmlOutputPath`, or `-JsonOutputPath`. The directory must already exist. The browser opens the HTML report unless you pass `-NoLaunch`.

Last 7 days, app-only, all four output files:

```powershell
.\ai-prompt-report.ps1 -Days 7 -TenantId 'contoso.onmicrosoft.com' -ClientId '<application (client) id>' `
    -CertificateThumbprint '<thumbprint>' -NoLaunch
```

An explicit window. `-Days` is ignored when both dates are supplied. Values may be local or UTC; they are converted to UTC.

```powershell
.\ai-prompt-report.ps1 -StartDate '2026-11-01' -EndDate '2026-11-08' -TenantId 'contoso.onmicrosoft.com' `
    -ClientId '<application (client) id>' -CertificateThumbprint '<thumbprint>' -NoLaunch
```

Specific users, and include the paired AI response in the JSON and HTML:

```powershell
.\ai-prompt-report.ps1 -UserPrincipalName 'alice@contoso.com','bob@contoso.com' -Days 30 `
    -IncludeResponses -NoLaunch -PassThru
```

Every enabled member, not only Copilot-licensed accounts. Unlicensed users are skipped and counted in a warning. This produces more 403 responses.

```powershell
.\ai-prompt-report.ps1 -AllUsers -Days 7 -TenantId 'contoso.onmicrosoft.com' -ClientId '<application (client) id>' `
    -CertificateThumbprint '<thumbprint>' -NoLaunch
```

Also collect Purview audit metadata (files, labels, jailbreak and XPIA, non-Copilot AI apps, Copilot Studio agent metadata). The audit query is submitted first and collected after the prompt download, so the wait overlaps the download instead of sitting in front of it.

```powershell
.\ai-prompt-report.ps1 -Days 14 -IncludePurviewAudit -IncludeResponses -TenantId 'contoso.onmicrosoft.com' `
    -ClientId '<application (client) id>' -CertificateThumbprint '<thumbprint>' -NoLaunch
```

These switches also turn the audit search on, even without `-IncludePurviewAudit`: `-AuditQueryId`, `-KeywordFilter`, `-ForceNewAuditQuery`, and a delegated session that you explicitly continue (or `-SkipInteractionHistory`). A delegated token cannot read prompt text, so Purview metadata is the only source, and it is labelled as the fallback. The script does not write that report unless you confirm it, or you pass `-SkipInteractionHistory` on a non-interactive host. `-SkipPurviewAudit` cannot be combined with `-IncludePurviewAudit`.

Tuning. `-ThrottleLimit` is the number of Graph calls in flight (1 to 30, default 8). `-ChunkDays 0` (the default) slices the date window into parallel pieces only when there are fewer users than workers. A large value such as `180` disables slicing. On PowerShell 5.1 the work is serial and `-ThrottleLimit` has no effect.

```powershell
.\ai-prompt-report.ps1 -Days 30 -ThrottleLimit 12 -ChunkDays 2 -TenantId 'contoso.onmicrosoft.com' `
    -ClientId '<application (client) id>' -CertificateThumbprint '<thumbprint>' -NoLaunch
```

HTML and JSON only:

```powershell
.\ai-prompt-report.ps1 -Days 7 -NoPromptExport -NoLaunch -TenantId 'contoso.onmicrosoft.com' `
    -ClientId '<application (client) id>' -CertificateThumbprint '<thumbprint>'
```

`-PassThru` returns one object with the file paths, counts, and warnings, which you can capture:

```powershell
$result = .\ai-prompt-report.ps1 -Days 7 -PassThru -NoLaunch -TenantId 'contoso.onmicrosoft.com' `
    -ClientId '<application (client) id>' -CertificateThumbprint '<thumbprint>'
$result.PromptsCsvPath
$result.PromptsWithTextCount
```

A run with no certificate does not silently write a metadata-only report. The script first tries to find an app and certificate. If it finds a safe one, it disconnects a delegated session, connects app-only, and collects prompt text. If it finds none, it prints the discovery result and asks `Continue without prompt text?` (default No, which stops). On a non-interactive host that cannot sign in for the search, it stops unless you pass `-SkipInteractionHistory` or `-UseDeviceCode`. A delegated token cannot call `getAllEnterpriseInteractions`. Pass `-NoAutoDiscover` to be asked before the search, as in version 1.5.0.

### Parameter reference

Values below match the script `param` block. `-WhatIf` and `-Confirm` come from `SupportsShouldProcess`.

| Parameter | Type | Default | Allowed | What it does |
| --- | --- | --- | --- | --- |
| `Days` | int | `7` | 1–180 | Lookback in days. Ignored when both `StartDate` and `EndDate` are set. |
| `StartDate` | datetime | none | | Window start, local or UTC. |
| `EndDate` | datetime | none | | Window end, local or UTC. Must be later than the start. |
| `UserPrincipalName` | string[] | none | | Limit the report to these UPNs. Skips directory enumeration. |
| `KeywordFilter` | string | none | | Keyword passed to the Purview audit query. Implies `-IncludePurviewAudit`. |
| `IncludeResponses` | switch | off | | Keep AI response text next to each prompt in JSON and HTML. |
| `TenantId` | string | none | non-empty | Tenant id or primary domain. Required for a new app-only connection. |
| `ClientId` | string | none | non-empty | Application (client) id. |
| `CertificateThumbprint` | string | none | non-empty | Certificate in `CurrentUser\My` or `LocalMachine\My`. |
| `CertificatePath` | string | none | non-empty | `.pfx` or `.cer` file for app-only authentication. |
| `CertificatePasswordEnvironmentVariable` | string | none | non-empty | Name of the environment variable that holds the `.pfx` password. |
| `ClientSecretEnvironmentVariable` | string | none | non-empty | Name of the environment variable that holds the client secret. |
| `Environment` | string | `Global` | `Global`, `USGov`, `USGovDoD` | Microsoft Graph cloud. |
| `OutputDirectory` | string | script directory | existing directory | Where timestamped files are written. |
| `HtmlOutputPath` | string | timestamped name | non-empty | Exact HTML path. Refuses to overwrite. |
| `JsonOutputPath` | string | timestamped name | non-empty | Exact JSON path. The CSV and TXT names are derived from this path. |
| `NoPromptExport` | switch | off | | Do not write the prompts CSV or TXT. HTML and JSON are still written. |
| `AuditQueryId` | string | none | non-empty | Read an existing Purview `auditLogQuery` instead of submitting one. Implies audit. |
| `ForceNewAuditQuery` | switch | off | | Submit a new Purview query instead of reusing a recent matching one. Implies audit. |
| `CreateApp` | switch | off | | Setup mode only. See Option A. Does not run the report. |
| `AppName` | string | `CIAOPS-AIPromptReport-ReadOnly` | non-empty | Display name used by `-CreateApp`. |
| `CertificateOutputPath` | string | `<AppName>.pfx` beside the script | non-empty | Where `-CreateApp` writes the private key. A `.cer` is written beside it. Existing files are kept. |
| `UseDeviceCode` | switch | off | | Device-code sign-in for discovery, `-CreateApp`, `-GrantMissingPermissions` and `-AddCertificateToApp`. Discovery uses it when the current session cannot list apps. |
| `DiscoverApp` | switch | off | | Read-only scan that stops unless you accept a result-A app. A normal report already scans automatically. See [Find an app you already have](#find-an-app-you-already-have). |
| `NoAutoDiscover` | switch | off | | Do not search automatically. Restores the version 1.5.0 question. `-SkipInteractionHistory` also skips the search. |
| `CertificateSearchPath` | string[] | script folder | folders or files; `Default` | Extra places to look for `.pfx`, `.cer` and `.pem` files during discovery. Windows certificate stores are always searched. When this is omitted, the script folder is searched too. |
| `GrantMissingPermissions` | switch | off | | Mode only. Adds the missing report roles to the app in `-AppId` and grants consent. Needs `-AppId`. Supports `-WhatIf`. |
| `AddCertificateToApp` | switch | off | | Mode only. Appends a new self-signed certificate to the app in `-AppId`, keeping existing keys. Needs `-AppId`. Supports `-WhatIf`. |
| `AppId` | string | none | GUID | Application (client) id for `-GrantMissingPermissions` or `-AddCertificateToApp`. |
| `IncludePurviewAudit` | switch | off | | Also run the Purview audit search. Cannot be combined with `SkipPurviewAudit`. |
| `AllUsers` | switch | off | | Query every enabled member instead of only Copilot-licensed users. |
| `ThrottleLimit` | int | `8` | 1–30 | Parallel Graph requests on PowerShell 7. Ignored on Windows PowerShell 5.1. |
| `ChunkDays` | int | `0` | 0–180 | Size of each parallel date slice. `0` slices only when there are fewer users than workers. A large value disables slicing. |
| `SkipPurviewAudit` | switch | off | | Do not query Purview. Interaction history only. |
| `SkipInteractionHistory` | switch | off | | Do not query interaction history. Purview metadata only. |
| `MaxUsers` | int | `500` | 1–10000 | Cap on directory-enumerated users. |
| `PollIntervalSeconds` | int | `5` | 1–60 | Delay between Purview audit status checks. |
| `QueryTimeoutSeconds` | int | `1800` | 0–86400 | How long to wait for the Purview query. `0` waits with no timeout. |
| `NoLaunch` | switch | off | | Do not open the HTML report. |
| `PassThru` | switch | off | | Emit a summary object (paths, counts, warnings). |

## Output

Four files, written together, unless `-NoPromptExport` is set. Default names look like:

```text
ai-prompt-report-20261202-093915-872.html
ai-prompt-report-20261202-093915-872.json
ai-prompt-report-20261202-093915-872-prompts.csv
ai-prompt-report-20261202-093915-872-prompts.txt
```

The stamp is local time, `yyyyMMdd-HHmmss-fff`. The CSV and TXT use the JSON file's base name plus `-prompts`.

Files are written to a temporary name in the same directory and moved into place only after they are complete. A failed run deletes anything it already published and leaves no partial report.

### HTML

A single self-contained file (no network needed to open it). It includes:

- Summary counts: interactions, verbatim prompts, active users, apps and hosts, labeled-resource accesses, web-grounded prompts, and security or policy flags.
- Per-user and per-app tables.
- A prompt table with search, category (Microsoft 365 Copilot, Copilot Studio / agents, connected and third-party AI), app or host, user, and a governance filter (verbatim text, jailbreak / XPIA / blocked, labeled resources, public web search). Column headers sort the visible rows.
- **Export visible to CSV**, **Export visible to JSON**, and **Print / save PDF**. Those buttons export the rows that pass the filters, not a second copy of the prompts file described below.
- Light and dark mode.

Prompt text is HTML-encoded. Accessed files, labels, and risk flags are filled in only when a Purview record was correlated.

### JSON

UTF-8, no BOM, depth enough for nested resources. Three properties:

- `metadata`: report version, timestamps, tenant, environment, authentication mode, `authenticatedAs`, `applicationName` (the app display name, or `No app - signed-in user (delegated)`), `appSelection` (`Supplied`, `AutoDiscovered`, `ReusedSession`, or `Delegated`), `promptTextCollected` (`Yes` or `No`), window, whether responses were included, Purview query id and status, `promptContentAccess`, retrieval method, users queried, parallelism, and warnings. `Supplied` means `-ClientId` was passed with a certificate or secret. `AutoDiscovered` means discovery selected the app for this run. `ReusedSession` means an existing app-only session that can read prompt text was reused. `Delegated` means the report ran as the signed-in user and did not read prompt text.
- `summary`: `totalInteractions`, `promptsWithTextCount`, `metadataOnlyCount`, `uniqueUsers`, `uniqueApps`, `sensitiveResourceInteractions`, `webSearchInteractions`, `riskFlaggedInteractions`, plus `byUser`, `byAppHost`, and `byWorkload`.
- `prompts`: one object per interaction. Fields include `timestampUtc`, `userPrincipalName`, `userDisplayName`, `userId`, `promptText`, `promptTextAvailable`, `workload`, `appHost`, `appHostFriendly`, `appClass`, `agentName`, `promptSource`, `messageId`, `sessionId`, `webSearchUsed`, `sensitivityLabels`, `accessedResources`, `jailbreakDetected`, `xpiaDetected`, `policyBlocked`, and `riskFlags`. `responseText` is present only with `-IncludeResponses`.

`promptSource` is `InteractionHistoryOnly`, `PurviewAndInteractionHistory`, or `PurviewAuditOnly`.

### Prompts CSV

One row per user prompt that has text. Copilot responses are not rows. Sorted oldest first. UTF-8 with BOM, CRLF, RFC 4180 quoting so a prompt that contains line breaks or commas stays in one cell. A leading `=`, `+`, `-`, or `@` is prefixed with an apostrophe so Excel does not treat the cell as a formula. The text is not otherwise flattened or trimmed.

| Column | Meaning |
| --- | --- |
| `DateTime` | Australia/Sydney local time with a numeric offset, `yyyy-MM-dd HH:mm:ss +11:00`. This is Sydney time even when the computer is in another zone. |
| `DateTimeUtc` | UTC clock time, `yyyy-MM-dd HH:mm:ss UTC`. |
| `User` | User principal name. |
| `DisplayName` | Directory display name, when it was resolved. |
| `App/Host` | Friendly Copilot host, then the raw host, then the workload. |
| `Prompt` | Verbatim user prompt. |

```text
"DateTime","DateTimeUtc","User","DisplayName","App/Host","Prompt"
"2026-11-25 10:15:04 +11:00","2026-11-24 23:15:04 UTC","user@contoso.com","Example User","Microsoft 365 Copilot Chat","Summarise the Q4 board pack"
```

### Prompts TXT

Same rows, same order, UTF-8 with BOM. One block per prompt: a header line, the prompt, a blank line, then a line of 72 hyphens.

```text
2026-11-25 10:15:04 +11:00 | user@contoso.com | Microsoft 365 Copilot Chat
Summarise the Q4 board pack

------------------------------------------------------------------------
```

### `-PassThru` object

`HtmlReportPath`, `JsonReportPath`, `PromptsCsvPath`, `PromptsTxtPath`, `PromptsExportedCount`, `TenantId`, `Environment`, `AuthenticationMode`, `ApplicationName`, `AppSelection`, `PromptTextCollected`, `FilterStartDateTimeUtc`, `FilterEndDateTimeUtc`, `PurviewAuditQueryId`, `PurviewAuditStatus`, `TotalInteractions`, `PromptsWithTextCount`, `MetadataOnlyCount`, `UniqueUsers`, `UniqueApps`, `SensitiveResourceInteractions`, `WebSearchInteractions`, `RiskFlaggedInteractions`, `Warnings`. `AppSelection` is the same value as `metadata.appSelection`.

### Annotated console output

The transcript below follows a successful app-only run and a missing-permission run captured on PowerShell 7 on Linux. Tenant ids, application ids, and paths are placeholders. The console does not print prompt text. The captured banner said "fast edition" and "fast mode" because that run was the pre-rename build; the text below is what version 1.3.0 prints. The capture's settings block stopped at the JSON path. Version 1.3.0 also prints the prompts CSV and text paths, and those lines are included here.

```text
  ==================================================================
   MICROSOFT 365 COPILOT / AI PROMPT REPORT
  ==================================================================
   Read-only. Prompts come from the Microsoft Graph AI Interaction History.

  Settings
  --------------------
    Graph environment        : Global
    Window starts            : 2026-11-25 09:39 +11:00 (2026-11-24 22:39 UTC)
    Window ends              : 2026-12-02 09:39 +11:00 (2026-12-01 22:39 UTC)
    Users                    : All Copilot-licensed users
    Include AI responses     : No
    Parallel requests        : 8
    HTML report              : ./ai-prompt-report-20261202-093915-872.html
    JSON file                : ./ai-prompt-report-20261202-093915-872.json
    Prompts CSV              : ./ai-prompt-report-20261202-093915-872-prompts.csv
    Prompts text             : ./ai-prompt-report-20261202-093915-872-prompts.txt

  [1/4] Connect to Microsoft Graph and check permissions
  --------------------------------------------------------
    [OK] Connected to Microsoft Graph
    Tenant ID                : <tenant-id>
    Signed in as             : AppId:<application-client-id> (app-only)
    Authentication           : AppOnly
    App                      : <app display name>
    Prompt text              : Yes
    [OK] Permission check: AiEnterpriseInteraction.Read.All is granted

  [2/4] Purview audit search (optional extra metadata)
  ------------------------------------------------------
    Purview audit            : Off - not needed to read prompts (default)
    Add -IncludePurviewAudit for accessed files, sensitivity labels, risk flags and non-Copilot AI apps.

  [3/4] Retrieve prompts (Graph AI Interaction History)
  -------------------------------------------------------
    Finding Copilot-licensed users...
    User selection           : CopilotLicensed (SKU: <copilot-sku>)
    Users to query           : 3 (up to 8 requests at once)
    Requests                 : 12 (parallel, 2-day slices)
    Items retrieved          : 209 (prompts + responses) in 4.1s

  [4/4] Build the report files
  ------------------------------

  ==================================================================
   REPORT COMPLETE
  ==================================================================

  Summary
  --------------------
    Tenant                   : <tenant-id>
    Authentication           : AppOnly
    App                      : <app display name>
    Prompt text collected    : Yes
    Window starts            : 2026-11-25 09:39 +11:00 (2026-11-24 22:39 UTC)
    Window ends              : 2026-12-02 09:39 +11:00 (2026-12-01 22:39 UTC)
    Users queried            : 3
    Users with activity      : 1
    Prompts (with text)      : 60
    AI apps / hosts          : 3
    Warnings                 : 0
    Duration                 : 6s

    HTML report              : ./ai-prompt-report-20261202-093915-872.html
    JSON file                : ./ai-prompt-report-20261202-093915-872.json
    Prompts CSV              : ./ai-prompt-report-20261202-093915-872-prompts.csv  (60 row(s))
    Prompts text             : ./ai-prompt-report-20261202-093915-872-prompts.txt
```

How to read it:

- **Settings** is the window, who will be queried, and the four output paths. The run has not called Graph for prompts yet. If an output path already exists, the script stops before this banner and writes nothing.
- **[1/4]** is the sign-in. It always prints the auth mode, the app display name (or `No app - signed-in user (delegated)`), and whether prompt text can be collected. `AiEnterpriseInteraction.Read.All is granted` means the token's application roles include the export permission.
- **[2/4]** shows Purview is off. That is the default. Prompt text does not need it.
- **[3/4]** is the directory lookup and the parallel download. `209` items are prompts plus responses. `12` requests are 3 users across 2-day slices of a 7-day window, which is the automatic `-ChunkDays 0` behaviour when there are fewer users than the 8 workers.
- **[4/4]** and **REPORT COMPLETE** are local file writes. `Prompts (with text)` is 60, which matches the CSV row count. `Users with activity` is users who had at least one interaction, not the number of licensed users queried.

Missing permission. The app signed in, but the role is absent, and Purview was also refused, so there is no source left and the process exits 1. No files are written.

```text
  [1/4] Connect to Microsoft Graph and check permissions
  --------------------------------------------------------
    [OK] Connected to Microsoft Graph
    Tenant ID                : <tenant-id>
    Signed in as             : AppId:<application-client-id> (app-only)

  ------------------------------------------------------------------
  [!] ACTION NEEDED - prompt text cannot be read with this sign-in
  ------------------------------------------------------------------
    What is missing          : The app has no AiEnterpriseInteraction.Read.All permission.
    App (client) ID          : <application-client-id>
    Tenant ID                : <tenant-id>
    Why                      : Microsoft only offers AiEnterpriseInteraction.Read.All as an APPLICATION
                               permission. Signed-in (delegated) access is not supported for
                               this API, so an app registration with a certificate is needed.

    How to fix (choose one):
      1. Let this script create the app for you (one-off, needs an admin sign-in):
           .\ai-prompt-report.ps1 -CreateApp -WhatIf    # preview only
           .\ai-prompt-report.ps1 -CreateApp            # create it
      2. Or add the permission to an app you already have (Entra admin center):
           App registrations > your app > API permissions > Add a permission >
           Microsoft Graph > Application permissions > AiEnterpriseInteraction.Read.All
           > Grant admin consent for the tenant
      3. Then run the report with that app:
           .\ai-prompt-report.ps1 -TenantId <tenant> -ClientId <app id> `
               -CertificatePath <file.pfx> -CertificatePasswordEnvironmentVariable <ENVVAR>

  [X] The AI prompt report could not be completed.
      Reason: There is no usable data source. Prompt text needs the AiEnterpriseInteraction.Read.All
      application permission (see the notice above), and the Purview audit fallback was refused too
      (Forbidden) - the app probably also lacks AuditLogsQuery.Read.All.
      Run again with -Verbose or -Debug for technical detail. No report files were written.
```

`-CreateApp -WhatIf` prints the plan and a PowerShell `What if:` line, then `No sign-in performed and nothing was created (preview / declined).` It does not prompt for `YES` and does not ask for a certificate password.

## Troubleshooting

### ACTION NEEDED

The yellow notice means this session cannot read prompt text. The reason is one of:

| What is missing | Cause |
| --- | --- |
| No app / certificate supplied | The script would sign in as a user. Delegated tokens cannot call this API. |
| This is a signed-in user (delegated) session | Same limitation. Use `-ClientId` with a certificate or secret. |
| The app has no `AiEnterpriseInteraction.Read.All` permission | The app exists, and that application role is not on the token. Grant it and wait a few minutes. |
| Graph refused access (403, not a licence error) | The call was forbidden and the body was not a Copilot-licence or mailbox message. Treat it as a permission problem. |

The notice includes the exact `-CreateApp` and Entra admin-center steps. If Purview audit is also forbidden, the run stops with "There is no usable data source" and writes no files. Grant `AuditLogsQuery.Read.All` as well, or run again after the interaction permission is in place so the audit fallback is unnecessary.

### Interaction history skipped

`Interaction history: Skipped` together with `No app - signed-in user (delegated)` means the script is using a delegated Microsoft Graph session. Delegated tokens cannot call `getAllEnterpriseInteractions`, so prompt text is not collected. Version 1.6.0 searches for an app before it will do that. You see this line when the search found nothing usable, you passed `-NoAutoDiscover` and declined the search, or you passed `-SkipInteractionHistory`.

On an interactive host the script asks `Continue without prompt text?`. The default is No, which stops and writes nothing. On a non-interactive host it stops unless you pass `-SkipInteractionHistory` (Purview metadata only, no prompt text) or the search can run with the current session or `-UseDeviceCode`.

If the search printed result C or B, follow that guidance (`-GrantMissingPermissions`, import the certificate, or `-AddCertificateToApp`). Those commands are not run for you.

### Configured, consent pending

Discovery shows `0/3 granted (3 configured, consent pending)` when the app's API permissions list the report roles but an administrator has not granted consent. The app stays in the list even when this computer has no certificate for it, and it ranks above an app that needs new roles added.

Fix:

```powershell
.\ai-prompt-report.ps1 -GrantMissingPermissions -AppId '<application (client) id>'
```

Or in the Entra portal: App registrations > the app > API permissions > Grant admin consent. Wait 1 to 5 minutes, then run the report. If the certificate is not on this computer, import the PFX into `Cert:\CurrentUser\My` or pass `-CertificatePath`.

### 403 Copilot licence versus 403 permission

Both are HTTP 403. The script reads the error text.

- **Licence or mailbox.** The message matches "valid Copilot license", "Copilot license", or "no mailbox", or the status is 404 or 412. That user is skipped and listed in a warning. A licence 403 on the **first** user does not abort the run. The script keeps probing until a user returns a real answer.
- **Permission.** HTTP 401, or HTTP 403 whose text is not a licence or mailbox message. The script stops querying interaction history, prints ACTION NEEDED, and if audit was not requested it tries Purview once as a metadata fallback.

`-AllUsers`, or a tenant with no Copilot SKU, produces many licence 403s. That is expected. Prefer the default Copilot-licensed selection.

### Throttling

HTTP 429 is retried. The wait is the `Retry-After` value when Graph sends one, otherwise a short backoff, plus jitter, capped at 120 seconds. If runs are slow or keep retrying, lower `-ThrottleLimit` (try 4 or 8) rather than raising it toward 30. More workers than Microsoft's 30 requests per second per app per tenant only creates retries.

### Empty results

A completed run with `Prompts (with text): 0` and no error means Graph accepted the calls and returned nothing in the window. Check:

- The user has a Copilot licence and has used Copilot in that window. The console line `Users with activity` is the overlap.
- The window is long enough. The script suggests `-Days 30` when a successful query returns no prompts.
- A retention policy has not already deleted the interactions. See the retention limitation above.
- You did not pass `-SkipInteractionHistory`.
- You are not expecting Copilot Studio agent transcripts. Those are not in this API.

### PowerShell 5.1

The script loads, then downloads one user at a time. `-ThrottleLimit` is ignored. There is no `ForEach-Object -Parallel`. **Version 1.6.0 has not been tested on Windows PowerShell 5.1.** Use PowerShell 7 for the parallel path. Colour output needs a console host that supports it. Redirected output does not use in-place status lines. The printed PFX line uses `Read-Host -MaskInput`, which is PowerShell 7; the same hint explains the 5.1 alternative.

### Other failures

- **Output file already exists.** Move or rename the previous report, or pass a new `-HtmlOutputPath` and `-JsonOutputPath`. The CSV and TXT follow the JSON base name, so they collide too.
- **Certificate password.** The environment variable named by `-CertificatePasswordEnvironmentVariable` must be set in that session. The script never accepts the password as a parameter.
- **`-CreateApp` password mismatch or shorter than 8 characters.** Nothing is written. Run `-CreateApp` again. If upload of the public key fails after the `.pfx` is written, the script prints the `.cer` path so you can upload it under **Certificates & secrets**.
- **More than one app with the same display name.** `-CreateApp` stops. Pass `-AppName` or remove the extra registration.
- **Permissions just granted.** Wait 1 to 5 minutes and run the report again.
- **Discovery: "Insufficient privileges" or 403 when reading apps.** The account needs to read app registrations (for example Global Reader or Application Administrator) and must consent to `Application.Read.All`. If your tenant requires admin consent for that scope, ask an admin to consent once, or use a session that already holds `Application.Read.All`/`Directory.Read.All`.
- **Discovery says no certificates were found.** Pass `-CertificateSearchPath` with the folder holding your `.pfx`, `.cer` or `.pem` files (or `Default`). On Windows, the certificate must be in `CurrentUser\My` or `LocalMachine\My`, be valid today, and have a private key. A public-only `.cer` is not enough to sign in.
- **A password-protected `.pfx` is "not identified".** Discovery does not open password-protected files. Put the matching `.cer` or `.pem` (same file name) beside it, or name the `.pfx` with its 40-character thumbprint, and run again.
- **The app is in the tenant but discovery does not list it.** Apps registered in another tenant (a multi-tenant app that only has a service principal here) are not listed, because their certificates are not on a tenant-owned app. Use the app in its home tenant, or register one here.
- **Discovery shows the roles but the report still fails with a permission error.** Roles can take 1 to 5 minutes to apply after consent. Also confirm the roles show as granted (consent), not merely requested.
- **`-GrantMissingPermissions` or `-AddCertificateToApp` says `-AppId` is required.** Pass the application (client) id GUID printed by discovery.
- **`-GrantMissingPermissions` fails with Authorization_RequestDenied.** The admin needs to grant Graph application permissions (Global Administrator, or Privileged Role Administrator with Application Administrator).
- **A certificate identifier looks different in the Entra portal and in Graph.** Graph may return a certificate's thumbprint as base64 or as hex. The script handles both.
- **`-CreateApp` has not been run live.** Only `-WhatIf` has been tested. Confirm the preview, use a non-production tenant first if you can, and type `YES` only when the printed plan is what you want.

**Test status for 1.6.0.** The automatic discovery decision (when to search, which app is chosen, high-privilege refusal, `-NoAutoDiscover`, non-interactive stop, device-code sign-in, and `appSelection`) was tested with Pester 4.10.1 on PowerShell 7 against a simulated Graph. It was not run against a live tenant. Discovery outcomes A and B were run read-only against two live tenants on 1.4.0. Outcomes C and D, the ranking, `-GrantMissingPermissions`, `-AddCertificateToApp`, and choosing an app automatically have not been run against a live tenant. `-CreateApp` has only had `-WhatIf` exercised. Use `-WhatIf` before any command that changes the tenant.

Run again with `-Verbose` or `-Debug` for the Graph error detail. A failed run sets exit code 1.
