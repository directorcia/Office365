# Office 365 Security and Admin Scripts

Practical scripts, tools, and simulation assets for Microsoft 365 administration, security operations, and troubleshooting.

## Start Here

- Project wiki: [Get Started](https://github.com/directorcia/Office365/wiki)

## Simulators

Use these interactive simulators to walk through common Microsoft 365 security scenarios.

| Simulator | What it helps with |
| --- | --- |
| [M365 Login](https://directorcia.github.io/Office365/m365-login-sim.html) | Visualizes Microsoft 365 sign-in behavior, authentication stages, and Conditional Access decision points. |
| [M365 Mail Security](https://directorcia.github.io/Office365/m365-mail-security-sim.html) | Demonstrates Exchange Online and Defender for Office 365 mail flow, filtering, and policy evaluation order. |
| [M365 License Coverage](https://directorcia.github.io/Office365/m365-license-coverage-sim.html) | Compares selected Microsoft 365 products with security and compliance requirements, highlighting illustrative gaps and potential overlaps. |
| [Image Model Comparison](https://directorcia.github.io/Office365/image-comparison.html) | Compares image-generation results from different models, including creation dates and image properties. |
| [Grow Bugs](https://directorcia.github.io/Office365/grow-bugs.html) | Explores bug survival in seeded, configurable habitats with optional evolution and renewable food. |

## Games

- [Tigers in the Snow / Ardennes: Winter Offensive](https://directorcia.github.io/Office365/tigersinsnow/) — A browser-based retro wargame inspired by the Battle of the Bulge.

## Linux SharePoint certificate connection

`o365-connect-pnp-cert-linux.ps1` (version 1.1) creates a PnP certificate and connects to SharePoint Online on Linux.

- `-DeviceCodeTimeoutSeconds` (default 900) is how long provisioning waits for device-code sign-in. Polling retries transient network read timeouts until that window ends. The Graph PowerShell SDK's own device-code sign-in stops after 120 seconds, so the script acquires the token itself.
- `-SharePointPermission` accepts `Sites.FullControl.All` (default), `Sites.Read.All`, or `Sites.Selected`. Graph `Application.Read.All` is still granted.
- `-ProvisionEntraApp` can reuse a PFX already on disk (`-CertificateFilePath` or `-CertificatePath`, or `-CertificateThumbprint`) instead of `-GenerateLocalCertificate`.
- Saved profiles match tenant, tenant id, organization, default domain, and profile name without case sensitivity. A vanity domain or tenant GUID matches a profile stored as the tenant's `*.onmicrosoft.com` domain. When several profiles match, pass `-ProfileName`.

## Windows AI application inventory

Run `.\ai-apps-report.ps1` in Windows PowerShell 5.1 or PowerShell 7 on Windows.
The script displays numbered, readable scan stages, saves a timestamped HTML report
in the current directory, and opens it in the default browser. Full documentation:
[Windows AI Application Inventory](./Windows-AI-Application-Inventory.md) (Wiki:
`https://github.com/directorcia/Office365/wiki/Windows-AI-Application-Inventory`).

```powershell
.\ai-apps-report.ps1
.\ai-apps-report.ps1 -UpdateCatalog
.\ai-apps-report.ps1 -CatalogPath C:\Config\custom-ai-catalog.json -OutputPath C:\Reports\AI-inventory.html -NoLaunch
.\ai-apps-report.ps1 -Elevate
.\ai-apps-report.ps1 -NoLaunch -PassThru
```

Detection rules use a layered catalog:

- **Local sidecar JSON (`ai-apps-catalog.json`):** Loaded automatically when present next to `ai-apps-report.ps1` (or from `-CatalogPath`), and merged with the built-in catalog so custom or newly added AI products, CLI tools, and keyword rules take effect without editing PowerShell code.
- **Opt-in online refresh (`-UpdateCatalog`):** Fetches the latest `ai-apps-catalog.json` over HTTPS (from `-CatalogUri`, defaulting to this repository), caches it locally to `CatalogPath` when writable, and falls back to the local or built-in catalog if offline.
- **Built-in offline fallback:** Embedded directly in `ai-apps-report.ps1` so single-file and air-gapped runs continue working even without `ai-apps-catalog.json`.

It scans installed-program registrations, Microsoft Store packages, running processes,
common application locations, AI commands on PATH, Start Menu and installed browser web
app shortcuts (`.lnk`), and extensions in standard Chrome, Edge, Brave, Arc, Perplexity
Comet, Vivaldi, Chromium, Opera, Firefox, Zen Browser and VS Code-family locations
across accessible Windows profiles. Administrator access is optional, but improves
other-user and Store coverage. When not elevated, the scan continues and displays
an exact command in the console and report for a broader scan. Use either option:

1. Run the script with `-Elevate` and approve the Windows prompt.
2. Open Start, search for PowerShell, select **Run as administrator**, approve the
   Windows prompt, and paste the non-`-Elevate` command shown by the script.

The elevated command creates a new timestamped report in the same output folder and
preserves `-NoLaunch` if selected. The script only requests elevation when `-Elevate`
is supplied. Pass `-PassThru` when scripting to receive the summary object on the pipeline.
Inaccessible sources and unloaded registry hives are reported explicitly.
No extra modules, software installation, hive mounting or network uploads are needed.

The searchable, sortable, printable, offline report includes a light/dark theme toggle,
evidence-type filtering, versions, users/profiles, browser extension enabled/disabled
states (where preferences are readable), locations, match evidence and source coverage.
Visible rows can be exported to CSV or JSON. Known AI-capable products and keyword-based
possible matches are separated. Evidence records are not unique app counts or proof
of AI use; extension files without readable state may be disabled or leftovers. Detection cannot guarantee
**all** AI applications: web-only tools without local shortcuts, custom locations, WSL/containers and AI
features hidden inside ordinary apps are outside scope. Reports contain local user
and path information and should be handled accordingly.

## Microsoft 365 Shadow AI and Cloud Discovery report

Run `.\ai-shadow-report.ps1` to export discovered cloud applications and optional
app-to-user associations from Microsoft Defender for Cloud Apps Cloud Discovery
through the Microsoft Graph beta API. It writes app and user CSV files plus a
self-contained, interactive HTML dashboard.

- Full documentation: [Shadow AI and Cloud Discovery Report](./ai-shadow-report.md)
- Requires Windows PowerShell 5.1 or PowerShell 7 and `Microsoft.Graph.Authentication`.
- Requests the delegated `CloudApp-Discovery.Read.All` permission.
- Uses 7-, 30-, or 90-day discovery periods and can process all streams or one stream.
- Supports `-AiOnly`, `-AiUsersOnly`, `-SkipUsers`, `-UpdateCatalog`, and `-PassThru`.

```powershell
.\ai-shadow-report.ps1
.\ai-shadow-report.ps1 -Days 30 -AiOnly -UpdateCatalog
.\ai-shadow-report.ps1 -Days 90 -StreamId "00000000-0000-0000-0000-000000000000" -NoLaunch
.\ai-shadow-report.ps1 -SkipUsers -PassThru
```

Traffic fields are app and stream aggregates, not per-user usage, and overlapping
streams must not be summed without verifying their source boundaries.

## Connect

- Twitter: [@directorcia](https://www.twitter.com/directorcia)
- Blog: [CIAOPS](https://blog.ciaops.com)
