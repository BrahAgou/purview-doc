# Purview Doc

**Document your Microsoft Purview sensitivity labels: how each label is configured, who it is published to (all users, administrative units, groups), and export it all to PowerPoint or Word.**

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
- **Exports**: **PowerPoint** and **Word**, in the language of the page (English or French). CSV of the labels.
- English and French, light and dark themes.

## Export (once per tenant, each time you want a fresh view)

```powershell
# 1. Modules (once). ExchangeOnlineManagement gives Connect-IPPSSession and the Purview cmdlets.
#    Microsoft.Graph.Authentication is optional: it resolves administrative units and groups to names and member counts.
Install-Module ExchangeOnlineManagement, Microsoft.Graph.Authentication -Scope CurrentUser

# 2. If Windows blocks the downloaded script, remove the "downloaded from the Internet" mark
Unblock-File .\Export-PurviewLabels.ps1

# 3. Run it in a NEW PowerShell window. Read-only. Writes purview-labels-<date>.json in the current folder.
.\Export-PurviewLabels.ps1 -UserPrincipalName admin@contoso.com

# 4. Only if Microsoft Graph failed during the export: add the names afterwards, in a new window
.\Export-PurviewLabels.ps1 -EnrichFile .\purview-labels-<date>.json
```

**Why a new window?** ExchangeOnlineManagement and the Microsoft Graph modules ship different versions of the same authentication libraries, and the first module loaded wins. The script connects to Graph *before* `Connect-IPPSSession`; if ExchangeOnlineManagement is already loaded in the window, Graph fails (`RefreshCacheAsync ... does not have an implementation`). The script then exports without Graph and tells you to run `-EnrichFile`.

| Parameter | Use |
| --- | --- |
| `-UserPrincipalName` | Admin account for Connect-IPPSSession |
| `-OutFile` | Path of the JSON file |
| `-SkipGraph` | Purview only: administrative units and groups stay as ids |
| `-IncludeRaw` | Adds every raw property of labels and policies (troubleshooting) |
| `-EnrichFile` | Runs only the Graph part on an existing export and rewrites it |

What it reads: `Get-Label`, `Get-LabelPolicy` (including `PolicyRBACScopes`, the administrative units), `Get-AutoSensitivityLabelPolicy`, `Get-AutoSensitivityLabelRule`; with Graph (delegated, read): `AdministrativeUnit.Read.All`, `Group.Read.All`, `User.ReadBasic.All`, `Organization.Read.All`.

Roles: **Compliance Administrator**, **Compliance Data Administrator** or **Global Reader** for Purview, plus a directory read role for Graph (Global Reader covers both).

Then open the page and load the JSON file. It is not stored by default: tick *Keep this export in this browser* to reopen it later (localStorage, this browser only). The export holds names of users, groups and administrative units: treat it as internal data.

## How it is computed

| | Rule |
| --- | --- |
| Label order | The label with the highest order number is the most sensitive |
| Policy order | A user in several policies gets the labels of all of them, and the settings of the policy with the highest order number |
| Audience | `All` → all users; administrative units → members of those units (with `All`) or the listed users and groups inside them; users and groups → resolved in Entra ID |
| Users reached | Estimate: exceptions are not subtracted, overlaps between groups are not removed |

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
- PowerPoint and Word libraries (PptxGenJS 3.12.0, docx 9.5.1) are loaded from jsDelivr or unpkg when you export, pinned with Subresource Integrity hashes: the browser refuses a file that differs from the published package.

## License

MIT
