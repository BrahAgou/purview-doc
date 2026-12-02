# Purview Doc

**Document your Microsoft Purview configuration — sensitivity labels first, plus DLP, retention and sensitive information types: how each label is configured, who it is published to (all users, administrative units, groups), who sees what, what changed since last time, and export it all to PowerPoint or Word.**

One HTML page, 100% client-side, read-only. No backend, no telemetry: the export file is read in your browser and sent nowhere.

**Try it with sample data:** `https://BrahAgou.github.io/purview-doc/` → *Try with sample data*

## Why an export script?

Microsoft Graph exposes the labels a user can see, but not the **label policies**: their targets (all users, administrative units, users, groups, exceptions) and their settings (default label, mandatory labeling…). These are only available in Security & Compliance PowerShell, which a browser cannot call. So:

1. `Export-PurviewLabels.ps1` reads the configuration (read-only) and writes a JSON file.
2. The page turns that file into a report and exports.

## What you get

- **Overview**: labels, published labels, labels with encryption, policies, administrative units used, unpublished labels; distribution by protection, scope, policy targeting and auto-labeling.
- **Label taxonomy**: label groups and sublabels in priority order, with their protection (encryption, header, footer, watermark, groups & sites settings, auto-labeling in apps) and their audience.
- **Who gets which labels**: one line for everyone, then one per administrative unit: users, policies reaching them, labels available (union of the policies) and the settings that apply (policy with the highest order number).
- **Labels**: every label with scope, protection and publication; detail panel with encryption permissions (who, which role), expiry, offline access, content marking, groups & sites settings, auto-labeling conditions, and every policy publishing it.
- **Publication**: each label policy in order, with its audience (all users, administrative units with member counts, users and groups with transitive member counts, exceptions, adaptive scopes), its labels and its settings. Table of the administrative units used (dynamic or assigned, rule, users).
- **Label × policy matrix**, with the default label of each policy.
- **Auto-labeling**: service-side policies (mode, label, locations, sensitive information types) and labels with auto-labeling in Office apps.
- **Points of attention**: unpublished labels, policies published to nobody or without labels, overlapping policies, empty or missing administrative units, unresolved targets, labels open to any authenticated user, mandatory labeling without default label, policies in simulation…
- **Who sees what**: sign in from the page (delegated, read-only), type a user: the page reads their administrative units and transitive groups in Entra ID and applies the label policies of the export — labels available, policy whose settings apply, policies that do not apply and why, labels missing and why.
- **Changes**: load an older export as a baseline; the page lists labels, label policies, auto-labeling, DLP and retention policies added, removed or modified, field by field (labels added or removed from a policy, audience, settings, encryption…). Exportable to Word for a change board.
- **DLP**: policies, mode (enforced, simulation, off), locations, administrative units, rules with what they detect and what they do (block, notify, override, incident report, alert, encrypt, device restrictions).
- **Retention**: retention policies (locations, keep / delete, duration, Preservation Lock, adaptive scopes) and retention labels.
- **Sensitive information types**: built-in and custom, and where each one is used (DLP, auto-labeling, retention).
- **Translations** of label names and tooltips, in the page and in the exports.
- **Best-practice checks**: label order (an encrypted label before a non-encrypted one), more than five top-level labels or sublabels, unlimited offline access, users targeted one by one, no default label for meetings, DLP in simulation or without action, retention policies deleting content on a whole workload, Preservation Lock.
- **Maturity**: a score out of 100 in the spirit of the Zero Trust Assessment — 28 weighted controls in 9 areas (taxonomy, publication, protection, automation, DLP, retention, prerequisites, adoption, coverage); controls without data are not counted.
- **Adoption**: from Activity explorer (`Export-ActivityExplorerData`, last 7 days by default, `-ActivityDays` up to 29): per label, applied, changed to, changed from, removed, downgraded, apps; published labels never used; most frequent justifications. Aggregated in the script: no user name is exported.
- **Teams & sites coverage**: Microsoft 365 groups and Teams per sensitivity label, groups and public groups without a label. From the export, or live from the page after sign-in.
- **Prerequisites**: co-authoring of encrypted files (`EnableLabelCoauth`), labels for SharePoint and OneDrive files (`EnableSpoAipMigration`), labels for groups & sites (`EnableMIPLabels`), super user feature and Rights Management service (AIPService module, optional step in Windows PowerShell 5.1), a policy reaching all users — each with why it matters and the command to fix it.
- **Anonymization**: replaces users, groups, administrative units, e-mail addresses and the words you choose (organization, subsidiaries) before sharing the page, the exports or the JSON; user justifications can be removed.
- **Exports**: **PowerPoint** and **Word**, in the language of the page (English or French), **summary** or **detailed**. CSV of the labels.
- English and French, light and dark themes.

## Export (once per tenant, each time you want a fresh view)

```powershell
# 1. Modules (once). ExchangeOnlineManagement gives Connect-IPPSSession and the Purview cmdlets.
#    Microsoft.Graph.Authentication is optional: it resolves administrative units and groups to names and member counts.
Install-Module ExchangeOnlineManagement, Microsoft.Graph.Authentication -Scope CurrentUser

# 2. If Windows blocks the downloaded script, remove the "downloaded from the Internet" mark
Unblock-File .\Export-PurviewLabels.ps1

# 3. Run it. Read-only. Writes purview-labels-<date>.json in the current folder.
.\Export-PurviewLabels.ps1 -UserPrincipalName admin@contoso.com

# 4. Only if the Graph step failed: add the names afterwards
.\Export-PurviewLabels.ps1 -EnrichFile .\purview-labels-<date>.json
```

**Why two PowerShell processes?** ExchangeOnlineManagement and the Microsoft Graph modules ship different versions of the same .NET assemblies (MSAL, PackageManagement…), and a .NET assembly cannot be loaded twice in one process. The script therefore runs itself twice with `-NoProfile`: once for Purview, once for Graph. Whatever your window or your profile has already loaded cannot interfere. If the Graph step fails anyway, the export is still usable: resolve the names later with `-EnrichFile`, or from the page after sign-in.

| Parameter | Use |
| --- | --- |
| `-UserPrincipalName` | Admin account for Connect-IPPSSession |
| `-OutFile` | Path of the JSON file |
| `-SkipGraph` | Purview only: administrative units and groups stay as ids |
| `-IncludeRaw` | Adds every raw property of labels and policies (troubleshooting) |
| `-EnrichFile` | Runs only the Graph part on an existing export and rewrites it |
| `-ActivityDays` | Days of label activity (1–29, default 7, 0 to skip) |
| `-SkipAip` | Skips the optional super user step (AIPService, Windows PowerShell 5.1) |

What it reads: `Get-Label`, `Get-LabelPolicy` (including `PolicyRBACScopes`, the administrative units), `Get-AutoSensitivityLabelPolicy`, `Get-AutoSensitivityLabelRule`, `Get-DlpCompliancePolicy`, `Get-DlpComplianceRule`, `Get-RetentionCompliancePolicy`, `Get-RetentionComplianceRule`, `Get-AppRetentionCompliancePolicy`, `Get-ComplianceTag`, `Get-DlpSensitiveInformationType`; `Get-PolicyConfig`, `Export-ActivityExplorerData`; with Graph (delegated, read): `Directory.Read.All` (administrative units, groups, users, group settings, labels of groups); optionally `Get-AipServiceSuperUserFeature`, `Get-AipServiceSuperUser`, `Get-AipServiceSuperUserGroup`, `Get-AipService`.

Roles: **Compliance Administrator**, **Compliance Data Administrator** or **Global Reader** for Purview, plus a directory read role for Graph (Global Reader covers both).

Then open the page and load the JSON file. By default it stays in this tab only and is erased when the tab closes. Tick *Remember this export on this device* to reopen it later: it is then encrypted with a passphrase you choose (AES-256-GCM, PBKDF2-SHA256 310,000 iterations) and expires after 30 days. The export holds names of users, groups and administrative units: treat it as internal data.

## Sign-in from the page (Who sees what, names resolution)

Optional. Needed for the *Who sees what* simulator, and to resolve administrative units and groups from the page when the export was made without Graph.

1. Entra admin center → **App registrations** → **New registration**, single tenant.
2. **Authentication** → **Add a platform** → **Single-page application** → redirect URI: the exact URL of the page, for example `https://brahagou.github.io/purview-doc/` (the page shows the value to copy).
3. **API permissions** → Microsoft Graph → **Delegated**: `Directory.Read.All` → **Grant admin consent**.
4. In the page, *Who sees what* → enter the tenant and the client ID → *Sign in*. The sign-in opens in a pop-up so the loaded export stays in the page. No secret: authorization code flow with PKCE, token kept in the tab (sessionStorage).

## How it is computed

| | Rule |
| --- | --- |
| Label order | The label with the highest order number is the most sensitive |
| Policy order | A user in several policies gets the labels of all of them, and the settings of the policy with the highest order number |
| Audience | `All` → all users; administrative units → members of those units (with `All`) or the listed users and groups inside them; users and groups → resolved in Entra ID |
| Users reached | Estimate: exceptions are not subtracted, overlaps between groups are not removed |
| Who sees what | Exceptions first (user or one of their groups), then administrative units, then `All`, users named, groups (transitive membership). Settings from the matching policy with the highest order number |
| Changes | Objects matched by id (name for auto-labeling); lists compared item by item |

## Security and data handling

| Data | Where it lives | Protection |
| --- | --- | --- |
| Loaded export (labels, policies, users, groups, administrative units) | This tab (`sessionStorage`), erased when the tab closes | Opt-in encrypted storage on the device (AES-256-GCM, passphrase never stored, 30-day expiry) |
| Access and refresh tokens (Who sees what, name resolution) | Page memory only | Never written to browser storage; gone on reload |
| Tenant ID, client ID, language, theme, export mode | `localStorage` | Not secret; removed by **Erase data from this browser** |

- A Content Security Policy limits connections to this site, `login.microsoftonline.com` and `graph.microsoft.com`, and scripts to the page itself.
- An export kept in clear text by version 1.0 is moved out of `localStorage` on the first load.
- PowerPoint and Word files you generate contain the same data: share them as internal documents.

## Run locally

```bash
cd docs && python -m http.server 8080
# then open http://localhost:8080/
```

## Host on GitHub Pages

Settings → Pages → *Deploy from a branch* → `main` / `docs`.

## Limits

- Adaptive scopes are listed, not resolved.
- The "who gets which labels" table reasons per administrative unit; members of a targeted group can sit in several units.
- PowerPoint and Word libraries (PptxGenJS 3.12.0, docx 9.5.1) ship with the page in `docs/vendor/`, checked against the npm registry and loaded with Subresource Integrity: no script comes from a CDN.

## License

MIT
