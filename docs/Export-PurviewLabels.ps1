<#
.SYNOPSIS
    Exports the Microsoft Purview sensitivity label configuration to a JSON file
    that Purview Doc (https://brahagou.github.io/purview-doc/) turns into a visual
    report, a PowerPoint deck and a Word document.

.DESCRIPTION
    Read-only. Nothing is changed in the tenant.
    1. Security & Compliance PowerShell (Connect-IPPSSession):
         Get-Label                       labels, sublabels, label groups, protection settings
         Get-LabelPolicy                 publishing policies: who gets which labels (all users,
                                         administrative units, users, groups, exceptions) and settings
         Get-AutoSensitivityLabelPolicy  auto-labeling policies (service side) and their rules
         Get-DlpCompliancePolicy / Rule  DLP policies, locations, conditions and actions
         Get-RetentionCompliancePolicy / Rule, Get-AppRetentionCompliancePolicy  retention policies
         Get-ComplianceTag               retention labels
         Get-DlpSensitiveInformationType sensitive information types (built-in and custom)
    2. Microsoft Graph (optional, skipped with -SkipGraph):
         resolves administrative unit ids, groups and users to names and member counts,
         and reads the organization name.

.PARAMETER OutFile
    Path of the JSON file. Default: .\purview-labels-<date>.json

.PARAMETER SkipGraph
    Do not connect to Microsoft Graph. Administrative units then show as ids.

.PARAMETER IncludeRaw
    Also export every raw property of each label and policy (for troubleshooting).

.PARAMETER UserPrincipalName
    Admin account for Connect-IPPSSession (avoids the account picker).

.PARAMETER ActivityDays
    Days of label activity to read from Activity explorer (Export-ActivityExplorerData), 1 to 29.
    Only counts per label are kept: no user name. 0 skips it. Default 7.

.PARAMETER SkipAip
    Skips the Azure Information Protection step (super user feature), which needs the AIPService
    module in Windows PowerShell 5.1.

.PARAMETER EnrichFile
    Only runs the Microsoft Graph part on an existing export (names and member counts of
    administrative units, users and groups), then rewrites the file. Use it when Graph
    failed during the export, in a new PowerShell window.

.EXAMPLE
    .\Export-PurviewLabels.ps1 -UserPrincipalName admin@contoso.com

.EXAMPLE
    .\Export-PurviewLabels.ps1 -EnrichFile .\purview-labels-2026-11-27.json

.NOTES
    The script runs each part in its own clean PowerShell process (-NoProfile): Purview first, then
    Microsoft Graph. ExchangeOnlineManagement and the Graph modules ship different versions of the same
    .NET assemblies and cannot share a process; modules loaded by your profile or your window cannot
    interfere either.
    Requires: ExchangeOnlineManagement 3.x. Optional: Microsoft.Graph.Authentication.
    Roles: Compliance Administrator, Compliance Data Administrator or Global Reader
    (Purview), plus a directory read role for Graph (Global Reader works for both).
#>
[CmdletBinding(PositionalBinding = $false)]
param(
    [string]$OutFile = (Join-Path (Get-Location) ("purview-labels-{0:yyyy-MM-dd}.json" -f (Get-Date))),
    [switch]$SkipGraph,
    [switch]$IncludeRaw,
    [string]$UserPrincipalName,
    [string]$EnrichFile,
    # Internal: the script runs itself in clean PowerShell processes, one per phase
    [ValidateSet('All', 'Purview', 'Graph', 'Aip')][string]$Phase = 'All',
    [ValidateRange(0, 29)][int]$ActivityDays = 7,
    [switch]$SkipAip
)

$ErrorActionPreference = 'Stop'
$ToolVersion = '2.1'
$warnings = [System.Collections.Generic.List[string]]::new()

function Write-Step($text) { Write-Host "  > $text" -ForegroundColor Cyan }

# Turns any value (string, deserialized object, list) into a plain string
function ConvertTo-Text($v) {
    if ($null -eq $v) { return $null }
    if ($v -is [string]) { return $v }
    if ($v -is [bool] -or $v -is [int] -or $v -is [long]) { return "$v" }
    if ($v -is [datetime]) { return $v.ToUniversalTime().ToString('o') }
    return "$v"
}

# Multi-valued properties come back as lists of strings or of objects: always return an array of strings
function ConvertTo-TextArray($v) {
    if ($null -eq $v) { return @() }
    return @(@($v) | Where-Object { $null -ne $_ -and "$_" -ne '' } | ForEach-Object { ConvertTo-Text $_ })
}

# A location of a policy (ExchangeLocation, ModernGroupLocation...) is either "All" or a user / group
function ConvertTo-Location($x) {
    if ($null -eq $x) { return $null }
    if ($x -is [string]) { return [ordered]@{ name = $x; display = $x; id = $null; type = $null } }
    $o = [ordered]@{ name = $null; display = $null; id = $null; type = $null }
    foreach ($p in 'Name', 'DisplayName', 'ImmutableIdentity', 'Type') {
        $prop = $x.PSObject.Properties[$p]
        if ($prop -and $prop.Value) {
            switch ($p) { 'Name' { $o.name = "$($prop.Value)" } 'DisplayName' { $o.display = "$($prop.Value)" } 'ImmutableIdentity' { $o.id = "$($prop.Value)" } 'Type' { $o.type = "$($prop.Value)" } }
        }
    }
    if (-not $o.name) { $o.name = "$x" }
    if (-not $o.display) { $o.display = $o.name }
    return $o
}
function ConvertTo-Locations($v) { if ($null -eq $v) { return @() }; return @(@($v) | Where-Object { $_ } | ForEach-Object { ConvertTo-Location $_ }) }

function Get-RawProps($obj) {
    $h = [ordered]@{}
    foreach ($p in $obj.PSObject.Properties) {
        if ($p.Name -in 'RunspaceId', 'PSComputerName', 'PSShowComputerName') { continue }
        $val = $p.Value
        if ($null -eq $val) { continue }
        if ($val -is [System.Collections.IEnumerable] -and $val -isnot [string]) { $h[$p.Name] = @(ConvertTo-TextArray $val) } else { $h[$p.Name] = ConvertTo-Text $val }
    }
    return $h
}

# ---------------------------------------------------------------- orchestration: one clean process per phase
if ($Phase -eq 'All') {
    $exe = (Get-Process -Id $PID).Path
    $common = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath)
    if ($EnrichFile) {
        & $exe @common -Phase Graph -EnrichFile $EnrichFile
        exit $LASTEXITCODE
    }
    $a = $common + @('-Phase', 'Purview', '-OutFile', $OutFile)
    if ($UserPrincipalName) { $a += @('-UserPrincipalName', $UserPrincipalName) }
    if ($IncludeRaw) { $a += '-IncludeRaw' }
    $a += @('-ActivityDays', $ActivityDays)
    Write-Host "`nStep 1/2 - Purview (Security & Compliance PowerShell), in a clean PowerShell process" -ForegroundColor White
    & $exe @a
    if ($LASTEXITCODE -ne 0) { Write-Host 'Purview export failed: see the error above.' -ForegroundColor Red; exit $LASTEXITCODE }
    if (-not $SkipGraph) {
        Write-Host "`nStep 2/2 - Microsoft Graph (names and member counts), in another clean PowerShell process" -ForegroundColor White
        & $exe @common -Phase Graph -EnrichFile $OutFile
        if ($LASTEXITCODE -ne 0) { Write-Host "Graph step failed: the export is usable without names. Resolve them later from the page (sign-in), or rerun: .\Export-PurviewLabels.ps1 -EnrichFile `"$OutFile`"" -ForegroundColor Yellow }
    }
    # Step 3 (optional): super user feature of Azure Information Protection, AIPService module, Windows PowerShell 5.1 only
    if (-not $SkipAip -and $IsWindows -ne $false -and (Get-Command powershell.exe -ErrorAction SilentlyContinue)) {
        & powershell.exe -NoProfile -Command 'if (Get-Module -ListAvailable AIPService) { exit 0 } else { exit 3 }'
        if ($LASTEXITCODE -eq 0) {
            Write-Host "`nStep 3 - Azure Information Protection (super user feature), in Windows PowerShell 5.1" -ForegroundColor White
            $side = "$OutFile.aip.json"
            & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -Phase Aip -EnrichFile $OutFile
            if ($LASTEXITCODE -eq 0 -and (Test-Path $side)) {
                # merged here, in plain JSON: Windows PowerShell 5.1 does not rewrite the main file
                $main = Get-Content -Path $OutFile -Raw -Encoding UTF8 | ConvertFrom-Json
                $main | Add-Member -NotePropertyName aip -NotePropertyValue (Get-Content -Path $side -Raw -Encoding UTF8 | ConvertFrom-Json) -Force
                $main | ConvertTo-Json -Depth 14 | Set-Content -Path $OutFile -Encoding UTF8
                Remove-Item $side -ErrorAction SilentlyContinue
            } else { Write-Host 'AIP step skipped or failed: the super user check will show as unknown.' -ForegroundColor Yellow }
        } else {
            Write-Host "`nTip: Install-Module AIPService (in Windows PowerShell 5.1) to also check the super user feature." -ForegroundColor DarkGray
        }
    }
    Write-Host "`nOpen https://brahagou.github.io/purview-doc/ and load $OutFile`n" -ForegroundColor Green
    exit 0
}
if ($Phase -eq 'Purview') { $SkipGraph = $true }
if ($Phase -eq 'Aip') {
    # Writes a small side file; the calling process merges it into the export
    Import-Module AIPService
    Write-Host '  > Connecting to Azure Information Protection (Connect-AipService)' -ForegroundColor Cyan
    if ($UserPrincipalName) { Connect-AipService -ErrorAction Stop | Out-Null } else { Connect-AipService -ErrorAction Stop | Out-Null }
    $su = @(); try { $su = @(Get-AipServiceSuperUser | ForEach-Object { if ($_.EmailAddress) { "$($_.EmailAddress)" } else { "$_" } }) } catch { }
    $aip = [ordered]@{
        functionalState  = "$(try { Get-AipService } catch { '' })"
        superUserFeature = "$(try { Get-AipServiceSuperUserFeature } catch { '' })"
        superUsers       = $su
        superUserGroup   = "$(try { Get-AipServiceSuperUserGroup } catch { '' })"
        readAt           = (Get-Date).ToUniversalTime().ToString('o')
    }
    $aip | ConvertTo-Json -Depth 4 | Set-Content -Path "$EnrichFile.aip.json" -Encoding UTF8
    try { Disconnect-AipService | Out-Null } catch { }
    Write-Host "    Super user feature: $($aip.superUserFeature), $($su.Count) super user(s)"
    exit 0
}

Write-Host "`nPurview Doc - export of the sensitivity label configuration (read-only)`n" -ForegroundColor White

# ---------------------------------------------------------------- 0. Microsoft Graph first
# ExchangeOnlineManagement and the Microsoft Graph modules ship different versions of the same
# authentication libraries. Whichever module loads first wins: Graph must load before
# Connect-IPPSSession, otherwise Graph fails ("RefreshCacheAsync ... does not have an implementation").
$graphConnected = $false
$graphError = $null
if (-not $SkipGraph) {
    if (-not (Get-Module -ListAvailable Microsoft.Graph.Authentication)) {
        $warnings.Add('Module Microsoft.Graph.Authentication not installed: administrative units and groups show as ids. Install-Module Microsoft.Graph.Authentication -Scope CurrentUser')
    } elseif ((Get-Module ExchangeOnlineManagement) -and -not (Get-Module Microsoft.Graph.Authentication)) {
        $warnings.Add('Microsoft Graph skipped: ExchangeOnlineManagement was already loaded in this PowerShell window, and Graph cannot load after it. Run the script in a new window, or later: .\Export-PurviewLabels.ps1 -EnrichFile <file>')
        Write-Host '  ! ExchangeOnlineManagement is already loaded in this window: Microsoft Graph cannot load after it.' -ForegroundColor Yellow
        Write-Host '    The export continues without names of administrative units and groups. Then run in a NEW window:' -ForegroundColor Yellow
        Write-Host "    .\Export-PurviewLabels.ps1 -EnrichFile `"$OutFile`"" -ForegroundColor Yellow
    } else {
        try {
            Write-Step 'Connecting to Microsoft Graph first (names of administrative units and groups)'
            Import-Module Microsoft.Graph.Authentication
            Connect-MgGraph -Scopes 'Directory.Read.All' -NoWelcome
            $graphConnected = $true
        } catch {
            $graphError = $_.Exception.Message
            $warnings.Add("Microsoft Graph: $graphError")
            Write-Host "  ! Microsoft Graph connection failed: $graphError" -ForegroundColor Yellow
            if ($PSVersionTable.PSEdition -eq 'Desktop') {
                Write-Host '    You are in Windows PowerShell 5.1, where the Graph and Exchange modules often clash. Run the script in PowerShell 7 (pwsh).' -ForegroundColor Yellow
            }
            $loaded = Get-Module -ListAvailable Microsoft.Graph.Authentication | Select-Object -ExpandProperty Version -Unique
            if (@($loaded).Count -gt 1) { Write-Host "    Several versions of Microsoft.Graph.Authentication are installed ($($loaded -join ', ')): keep only the latest." -ForegroundColor Yellow }
        }
    }
}

$exportedAt = (Get-Date).ToUniversalTime().ToString('o')
if ($EnrichFile) {
    Write-Step "Reading $EnrichFile"
    $data = Get-Content -Path $EnrichFile -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($data.tool -ne 'purview-doc') { throw "$EnrichFile is not a Purview Doc export" }
    if (-not $graphConnected) { throw "Microsoft Graph is not connected, nothing to enrich. $(if ($graphError) { "Cause: $graphError" } elseif ($SkipGraph) { 'Remove -SkipGraph.' } else { 'See the message above.' })" }
    $labels = @($data.labels); $policies = @($data.policies); $autoPolicies = @($data.autoPolicies)
    $dlp = @($data.dlp); $retention = @($data.retention); $retentionLabels = @($data.retentionLabels); $sits = @($data.sits)
    $policyConfig = $data.policyConfig; $activity = $data.activity
    $exportedAt = $data.exportedAt
    if (-not $PSBoundParameters.ContainsKey('OutFile')) { $OutFile = (Resolve-Path $EnrichFile).Path }
    foreach ($w in @($data.warnings)) { if ($w -and $w -notmatch 'Microsoft Graph|Graph\.Authentication|EnrichFile') { $warnings.Add($w) } }
} else {

# ---------------------------------------------------------------- 1. Security & Compliance
if (-not (Get-Command Get-Label -ErrorAction SilentlyContinue)) {
    if (-not (Get-Module -ListAvailable ExchangeOnlineManagement)) {
        throw "Module ExchangeOnlineManagement missing. Install it with: Install-Module ExchangeOnlineManagement -Scope CurrentUser"
    }
    Write-Step 'Connecting to Security & Compliance PowerShell (Connect-IPPSSession)'
    Import-Module ExchangeOnlineManagement
    if ($UserPrincipalName) { Connect-IPPSSession -UserPrincipalName $UserPrincipalName -ShowBanner:$false | Out-Null }
    else { Connect-IPPSSession -ShowBanner:$false | Out-Null }
}

Write-Step 'Reading labels (Get-Label)'
try { $rawLabels = @(Get-Label -IncludeDetailedLabelActions) } catch { $rawLabels = @(Get-Label) }

$labels = foreach ($l in $rawLabels) {
    $flat = [ordered]@{}
    # Flattened protection properties when the service returns them (fallback for LabelActions)
    foreach ($p in $l.PSObject.Properties) {
        if ($p.Name -match '^(Encryption|ContentMarking|ApplyContentMarking|ApplyWaterMarking|SiteAndGroup|SiteExternalSharing|TeamsAllow|TeamsLobby|TeamsPresenters|TeamsRecord|TeamsEnd|TeamsCopyRestriction|TeamsProtection|DefaultSharingLink|AutoLabeling)' -and $null -ne $p.Value -and "$($p.Value)" -ne '') {
            $flat[$p.Name] = if ($p.Value -is [System.Collections.IEnumerable] -and $p.Value -isnot [string]) { @(ConvertTo-TextArray $p.Value) } else { ConvertTo-Text $p.Value }
        }
    }
    $isGroup = $null
    foreach ($n in 'IsLabelGroup', 'IsParent') { if ($l.PSObject.Properties[$n]) { $isGroup = [bool]$l.$n; break } }
    $o = [ordered]@{
        id            = ConvertTo-Text $(if ($l.ImmutableId) { $l.ImmutableId } else { $l.Guid })
        guid          = ConvertTo-Text $l.Guid
        name          = ConvertTo-Text $l.Name
        displayName   = ConvertTo-Text $l.DisplayName
        parentId      = ConvertTo-Text $l.ParentId
        parentName    = ConvertTo-Text $l.ParentLabelDisplayName
        isGroup       = $isGroup
        priority      = $l.Priority
        tooltip       = ConvertTo-Text $l.Tooltip
        comment       = ConvertTo-Text $l.Comment
        contentType   = ConvertTo-Text $l.ContentType
        disabled      = [bool]$l.Disabled
        mode          = ConvertTo-Text $l.Mode
        settings      = @(ConvertTo-TextArray $l.Settings)
        labelActions  = @(ConvertTo-TextArray $l.LabelActions)
        conditions    = ConvertTo-Text $l.Conditions
        localeSettings= @(ConvertTo-TextArray $l.LocaleSettings)
        flat          = $flat
        whenChanged   = ConvertTo-Text $(if ($l.WhenChangedUTC) { $l.WhenChangedUTC } else { $l.WhenChanged })
    }
    if ($IncludeRaw) { $o.raw = Get-RawProps $l }
    [pscustomobject]$o
}
Write-Host "    $(@($labels).Count) labels"

Write-Step 'Reading label policies (Get-LabelPolicy)'
$rawPolicies = @(Get-LabelPolicy)
$policies = foreach ($p in $rawPolicies) {
    # Administrative units: PolicyRBACScopes (Entra object ids)
    $aus = @()
    foreach ($prop in $p.PSObject.Properties) { if ($prop.Name -match 'RBACScope|AdminUnit|AdministrativeUnit' -and $prop.Value) { $aus += ConvertTo-TextArray $prop.Value } }
    $o = [ordered]@{
        id                 = ConvertTo-Text $(if ($p.ImmutableId) { $p.ImmutableId } else { $p.Guid })
        name               = ConvertTo-Text $p.Name
        comment            = ConvertTo-Text $p.Comment
        priority           = $p.Priority
        enabled            = $(if ($null -ne $p.Enabled) { [bool]$p.Enabled } else { $true })
        mode               = ConvertTo-Text $p.Mode
        labels             = @(ConvertTo-TextArray $p.Labels)
        scopedLabels       = @(ConvertTo-TextArray $p.ScopedLabels)
        exchange           = @(ConvertTo-Locations $p.ExchangeLocation)
        exchangeException  = @(ConvertTo-Locations $p.ExchangeLocationException)
        groups             = @(ConvertTo-Locations $p.ModernGroupLocation)
        groupsException    = @(ConvertTo-Locations $p.ModernGroupLocationException)
        adaptiveScopes     = @(ConvertTo-TextArray $p.ExchangeAdaptiveScopes)
        adminUnits         = @($aus | Select-Object -Unique)
        settings           = @(ConvertTo-TextArray $p.Settings)
        advancedSettings   = ConvertTo-Text $(if ($p.PSObject.Properties['AdvancedSettings']) { $p.AdvancedSettings | ConvertTo-Json -Compress -Depth 5 })
        distributionStatus = ConvertTo-Text $p.DistributionStatus
        whenChanged        = ConvertTo-Text $(if ($p.WhenChangedUTC) { $p.WhenChangedUTC } else { $p.WhenChanged })
    }
    if ($IncludeRaw) { $o.raw = Get-RawProps $p }
    [pscustomobject]$o
}
Write-Host "    $(@($policies).Count) policies"

Write-Step 'Reading auto-labeling policies (Get-AutoSensitivityLabelPolicy)'
$autoPolicies = @()
try {
    $autoPolicies = foreach ($a in @(Get-AutoSensitivityLabelPolicy)) {
        $aus = @(); foreach ($prop in $a.PSObject.Properties) { if ($prop.Name -match 'RBACScope' -and $prop.Value) { $aus += ConvertTo-TextArray $prop.Value } }
        $rules = @()
        try {
            $rules = foreach ($r in @(Get-AutoSensitivityLabelRule -Policy $a.Name)) {
                [pscustomobject][ordered]@{
                    name      = ConvertTo-Text $r.Name
                    disabled  = [bool]$r.Disabled
                    workload  = ConvertTo-Text $r.Workload
                    sit       = ConvertTo-Text $(if ($r.ContentContainsSensitiveInformation) { $r.ContentContainsSensitiveInformation | ConvertTo-Json -Compress -Depth 12 })
                    advanced  = ConvertTo-Text $r.AdvancedRule
                }
            }
        } catch { $warnings.Add("Rules of auto-labeling policy '$($a.Name)': $($_.Exception.Message)") }
        [pscustomobject][ordered]@{
            id          = ConvertTo-Text $a.Guid
            name        = ConvertTo-Text $a.Name
            comment     = ConvertTo-Text $a.Comment
            mode        = ConvertTo-Text $a.Mode
            enabled     = $(if ($null -ne $a.Enabled) { [bool]$a.Enabled } else { $true })
            priority    = $a.Priority
            label       = ConvertTo-Text $a.ApplySensitivityLabel
            exchange    = @(ConvertTo-Locations $a.ExchangeLocation)
            sharePoint  = @(ConvertTo-Locations $a.SharePointLocation)
            oneDrive    = @(ConvertTo-Locations $a.OneDriveLocation)
            adminUnits  = @($aus | Select-Object -Unique)
            whenChanged = ConvertTo-Text $(if ($a.WhenChangedUTC) { $a.WhenChangedUTC } else { $a.WhenChanged })
            rules       = @($rules)
        }
    }
} catch { $warnings.Add("Auto-labeling policies not read: $($_.Exception.Message)") }
Write-Host "    $(@($autoPolicies).Count) auto-labeling policies"


# ---------------------------------------------------------------- 1b. DLP, retention, sensitive information types
# Property bag for rules: only the useful properties, complex values (hashtables, lists of hashtables) as JSON
function Get-PropBag($obj, [string]$pattern) {
    $h = [ordered]@{}
    foreach ($p in $obj.PSObject.Properties) {
        if ($p.Name -notmatch $pattern) { continue }
        $v = $p.Value
        if ($null -eq $v -or "$v" -eq '') { continue }
        if ($v -is [string] -or $v -is [bool] -or $v -is [int] -or $v -is [long] -or $v -is [datetime] -or $v -is [enum]) { $h[$p.Name] = ConvertTo-Text $v; continue }
        $arr = @($v)
        if ($arr.Count -eq 0) { continue }
        if ($arr[0] -is [string] -or $arr[0] -is [enum] -or $arr[0] -is [int]) { $h[$p.Name] = @(ConvertTo-TextArray $arr) }
        else { $h[$p.Name] = ($v | ConvertTo-Json -Compress -Depth 12) }
    }
    return $h
}
# Every *Location / *LocationException / *AdaptiveScopes property of a policy
function Get-PolicyLocations($obj) {
    $h = [ordered]@{}
    foreach ($p in $obj.PSObject.Properties) {
        if ($p.Name -match '(Location|LocationException|AdaptiveScopes|AdaptiveScopesException)$' -and $p.Value -and @($p.Value).Count) { $h[$p.Name] = @(ConvertTo-Locations $p.Value) }
    }
    return $h
}
function Get-Aus($obj) { $a = @(); foreach ($p in $obj.PSObject.Properties) { if ($p.Name -match 'RBACScope' -and $p.Value) { $a += ConvertTo-TextArray $p.Value } }; return @($a | Select-Object -Unique) }
$ruleProps = '^(Disabled|Priority|Mode|Workload|Comment|ContentContainsSensitiveInformation|AdvancedRule|BlockAccess|BlockAccessScope|NotifyUser|NotifyUserType|NotifyAllowOverride|NotifyPolicyTipCustomText|NotifyEmailCustomText|NotifyEndpointUser|GenerateIncidentReport|IncidentReportContent|GenerateAlert|ReportSeverityLevel|AlertProperties|EncryptRMSTemplate|RestrictAccess|RestrictBrowserAccess|EndpointDlpRestrictions|AccessScope|ContentPropertyContainsWords|DocumentIsUnsupported|DocumentIsPasswordProtected|ContentExtensionMatchesWords|ContentIsShared|ContentIsNotLabeled|ContentContainsSensitiveLabel|From.*|SentTo.*|RecipientDomainIs|SenderDomainIs|ExceptIf.*|Moderate|RedirectMessageTo|RemoveRMSTemplate|ApplyHtmlDisclaimer|StopPolicyProcessing|RuleErrorAction)$'

$dlp = @(); $retention = @(); $retentionLabels = @(); $sits = @()
Write-Step 'Reading DLP policies (Get-DlpCompliancePolicy, Get-DlpComplianceRule)'
try {
    $allDlpRules = @(Get-DlpComplianceRule)
    $dlp = foreach ($d in @(Get-DlpCompliancePolicy)) {
        $rules = foreach ($r in @($allDlpRules | Where-Object { "$($_.ParentPolicyName)" -eq "$($d.Name)" -or "$($_.Policy)" -eq "$($d.Guid)" -or "$($_.Policy)" -eq "$($d.Identity)" })) {
            [pscustomobject][ordered]@{ name = ConvertTo-Text $r.Name; props = Get-PropBag $r $ruleProps }
        }
        $o = [ordered]@{
            id = ConvertTo-Text $d.Guid; name = ConvertTo-Text $d.Name; comment = ConvertTo-Text $d.Comment
            mode = ConvertTo-Text $d.Mode; enabled = $(if ($null -ne $d.Enabled) { [bool]$d.Enabled } else { $true })
            priority = $d.Priority; workload = ConvertTo-Text $d.Workload; type = ConvertTo-Text $d.Type
            locations = Get-PolicyLocations $d; adminUnits = Get-Aus $d
            whenChanged = ConvertTo-Text $(if ($d.WhenChangedUTC) { $d.WhenChangedUTC } else { $d.WhenChanged })
            rules = @($rules)
        }
        if ($IncludeRaw) { $o.raw = Get-RawProps $d }
        [pscustomobject]$o
    }
} catch { $warnings.Add("DLP policies not read: $($_.Exception.Message)") }
Write-Host "    $(@($dlp).Count) DLP policies"

Write-Step 'Reading retention policies (Get-RetentionCompliancePolicy, Get-RetentionComplianceRule)'
$retRuleProps = '^(Disabled|Mode|Workload|Comment|RetentionDuration|RetentionDurationDisplayHint|RetentionComplianceAction|ExpirationDateOption|ContentMatchQuery|ContentContainsSensitiveInformation|PublishComplianceTag|ApplyComplianceTag|ExcludedItemClasses|IsAdaptive)$'
try {
    $retSources = @(@(Get-RetentionCompliancePolicy -DistributionDetail) | ForEach-Object { [pscustomobject]@{ p = $_; app = $false } })
    try { $retSources += @(@(Get-AppRetentionCompliancePolicy -ErrorAction Stop) | ForEach-Object { [pscustomobject]@{ p = $_; app = $true } }) } catch { }
    $retention = foreach ($src in $retSources) {
        $d = $src.p; $isApp = $src.app
        if (-not $d) { continue }
        $rules = @()
        try {
            $rr = if ($isApp) { @(Get-AppRetentionComplianceRule -Policy $d.Guid.ToString() -ErrorAction Stop) } else { @(Get-RetentionComplianceRule -Policy $d.Guid.ToString() -ErrorAction Stop) }
            $rules = foreach ($r in $rr) { [pscustomobject][ordered]@{ name = ConvertTo-Text $r.Name; props = Get-PropBag $r $retRuleProps } }
        } catch { $warnings.Add("Rules of retention policy '$($d.Name)': $($_.Exception.Message)") }
        $o = [ordered]@{
            id = ConvertTo-Text $d.Guid; name = ConvertTo-Text $d.Name; comment = ConvertTo-Text $d.Comment
            mode = ConvertTo-Text $d.Mode; enabled = $(if ($null -ne $d.Enabled) { [bool]$d.Enabled } else { $true })
            app = [bool]$isApp; applications = @(ConvertTo-TextArray $d.Applications)
            restrictive = [bool]$d.RestrictiveRetention; adaptive = [bool]$d.IsAdaptivePolicy
            workload = ConvertTo-Text $d.Workload; distributionStatus = ConvertTo-Text $d.DistributionStatus
            locations = Get-PolicyLocations $d; adminUnits = Get-Aus $d
            whenChanged = ConvertTo-Text $(if ($d.WhenChangedUTC) { $d.WhenChangedUTC } else { $d.WhenChanged })
            rules = @($rules)
        }
        if ($IncludeRaw) { $o.raw = Get-RawProps $d }
        [pscustomobject]$o
    }
} catch { $warnings.Add("Retention policies not read: $($_.Exception.Message)") }
Write-Host "    $(@($retention).Count) retention policies"

Write-Step 'Reading retention labels (Get-ComplianceTag)'
try {
    $retentionLabels = foreach ($c in @(Get-ComplianceTag)) {
        [pscustomobject][ordered]@{
            id = ConvertTo-Text $c.Guid; name = ConvertTo-Text $c.Name; comment = ConvertTo-Text $c.Comment
            duration = ConvertTo-Text $c.RetentionDuration; action = ConvertTo-Text $c.RetentionAction; type = ConvertTo-Text $c.RetentionType
            record = [bool]$c.IsRecordLabel; regulatory = [bool]$c.Regulatory; disposition = @(ConvertTo-TextArray $c.ReviewerEmail)
            eventType = ConvertTo-Text $c.EventType; mode = ConvertTo-Text $c.Mode
            whenChanged = ConvertTo-Text $(if ($c.WhenChangedUTC) { $c.WhenChangedUTC } else { $c.WhenChanged })
        }
    }
} catch { $warnings.Add("Retention labels not read: $($_.Exception.Message)") }
Write-Host "    $(@($retentionLabels).Count) retention labels"

Write-Step 'Reading sensitive information types (Get-DlpSensitiveInformationType)'
try {
    $sits = foreach ($t in @(Get-DlpSensitiveInformationType)) {
        [pscustomobject][ordered]@{
            id = ConvertTo-Text $t.Id; name = ConvertTo-Text $t.Name; publisher = ConvertTo-Text $t.Publisher
            type = ConvertTo-Text $t.Type; description = ConvertTo-Text $t.Description; confidence = ConvertTo-Text $t.RecommendedConfidence
            custom = -not ("$($t.Publisher)" -match '^Microsoft')
        }
    }
} catch { $warnings.Add("Sensitive information types not read: $($_.Exception.Message)") }
Write-Host "    $(@($sits).Count) sensitive information types ($(@($sits | Where-Object custom).Count) custom)"

# ---------------------------------------------------------------- 1c. Tenant settings and label activity
Write-Step 'Reading tenant settings (Get-PolicyConfig)'
$policyConfig = $null
try { $policyConfig = Get-PropBag (Get-PolicyConfig) '^(?!RunspaceId$|PSComputerName$|PSShowComputerName$|Identity$|Id$|Guid$|ObjectState$|OrganizationId$|DistinguishedName$|ExchangeVersion$|ObjectCategory$|ObjectClass$|OriginatingServer$|IsValid$|WhenCreated|WhenChanged)' }
catch { $warnings.Add("Tenant settings not read: $($_.Exception.Message)") }

function Get-FirstProp($o, [string[]]$names) { foreach ($n in $names) { $p = $o.PSObject.Properties[$n]; if ($p -and $null -ne $p.Value -and "$($p.Value)" -ne '') { return $p.Value } }; return $null }
$activity = $null
if ($ActivityDays -gt 0) {
    Write-Step "Reading label activity of the last $ActivityDays days (Export-ActivityExplorerData) - counts only, no user names"
    try {
        $agg = @{}; $just = @{}; $fields = [System.Collections.Generic.HashSet[string]]::new(); $total = 0; $truncated = $false
        function Get-Agg($k) { if (-not $k) { $k = '(none)' }; $k = "$k"; if (-not $agg.ContainsKey($k)) { $agg[$k] = [ordered]@{ label = $k; applied = 0; changedTo = 0; changedFrom = 0; removed = 0; downgradedFrom = 0; upgradedTo = 0; workloads = @{} } }; return $agg[$k] }
        $now = (Get-Date).ToUniversalTime()
        for ($d = $ActivityDays; $d -ge 1 -and -not $truncated; $d--) {
            # one call window per day (recommended for large volumes), 5000 records per page
            $start = $now.AddDays(-$d); $end = $now.AddDays(-$d + 1); $cookie = $null
            do {
                $p = @{ StartTime = $start; EndTime = $end; OutputFormat = 'Json'; PageSize = 5000; Filter1 = @('Activity', 'LabelApplied', 'LabelChanged', 'LabelRemoved') }
                if ($cookie) { $p.PageCookie = $cookie }
                $res = Export-ActivityExplorerData @p
                $rows = @(); if ($res.ResultData) { $rows = @($res.ResultData | ConvertFrom-Json) }
                foreach ($r in $rows) {
                    $total++
                    if ($fields.Count -lt 120) { foreach ($n in $r.PSObject.Properties.Name) { [void]$fields.Add($n) } }
                    $act = ("$($r.Activity)" -replace '\s', '').ToLower()
                    $new = Get-FirstProp $r @('SensitivityLabel', 'SensitivityLabelId', 'LabelId', 'SensitivityLabelName')
                    $old = Get-FirstProp $r @('OldSensitivityLabel', 'OldSensitivityLabelId', 'PreviousSensitivityLabel', 'OldSensitivityLabelName', 'OldLabelId')
                    $evt = "$(Get-FirstProp $r @('LabelEventType', 'EventType'))".ToLower()
                    $wl = "$(Get-FirstProp $r @('Workload', 'Application', 'ApplicationName'))"
                    $jt = "$(Get-FirstProp $r @('JustificationText', 'Justification'))"
                    switch -Regex ($act) {
                        'applied' { $a = Get-Agg $new; $a.applied++; if ($wl) { $a.workloads[$wl] = 1 + [int]$a.workloads[$wl] } }
                        'changed' {
                            $a = Get-Agg $new; $a.changedTo++; if ($wl) { $a.workloads[$wl] = 1 + [int]$a.workloads[$wl] }
                            $b = Get-Agg $old; $b.changedFrom++
                            if ($evt -match 'downgrad' -or $jt) { $b.downgradedFrom++ } elseif ($evt -match 'upgrad') { $a.upgradedTo++ }
                        }
                        'removed' { $b = Get-Agg $(if ($old) { $old } else { $new }); $b.removed++; if ($jt) { $b.downgradedFrom++ } }
                    }
                    if ($jt) { $k = "$old|$new|$($jt.Substring(0, [Math]::Min(200, $jt.Length)))"; $just[$k] = 1 + [int]$just[$k] }
                }
                $cookie = $res.WaterMark
                if ($total -ge 500000) { $truncated = $true }
            } while (-not $truncated -and $res.LastPage -ne $true -and $cookie)
        }
        $activity = [ordered]@{
            days = $ActivityDays; from = $now.AddDays(-$ActivityDays).ToString('o'); to = $now.ToString('o'); total = $total; truncated = $truncated
            byLabel = @($agg.Values | ForEach-Object { $_.workloads = [pscustomobject]$_.workloads; [pscustomobject]$_ })
            justifications = @($just.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 30 | ForEach-Object { $x = $_.Key -split '\|', 3; [pscustomobject][ordered]@{ from = $x[0]; to = $x[1]; text = $x[2]; count = $_.Value } })
            fields = @($fields)
        }
        Write-Host "    $total label events"
    } catch { $warnings.Add("Label activity not read (Export-ActivityExplorerData needs a role that can see Activity explorer): $($_.Exception.Message)") }
}

} # end of the Security & Compliance export

# ---------------------------------------------------------------- 2. Microsoft Graph (names and member counts)
$org = [ordered]@{ name = $null; id = $null; domain = $null }
$adminUnits = @()
$principals = @()
$graphOk = $false
$tenantSettings = $null
$coverage = $null

function Invoke-G([string]$uri, [switch]$Count) {
    $h = @{ ConsistencyLevel = 'eventual' }
    if ($Count) {
        $r = Invoke-MgGraphRequest -Method GET -Uri $uri -Headers $h -OutputType HttpResponseMessage
        return [int]($r.Content.ReadAsStringAsync().Result)
    }
    return Invoke-MgGraphRequest -Method GET -Uri $uri -Headers $h -OutputType PSObject
}
function Get-GAll([string]$uri) {
    $out = @(); while ($uri) { $r = Invoke-G $uri; $out += @($r.value); $uri = $r.'@odata.nextLink' }; return $out
}
function Get-UserCount([string]$uri) { try { return Invoke-G "$uri/microsoft.graph.user/`$count" -Count } catch { return $null } }

if ($graphConnected) {
    if ($true) {
        try {
            $graphOk = $true

            $o = (Invoke-G 'https://graph.microsoft.com/v1.0/organization?$select=id,displayName,verifiedDomains').value | Select-Object -First 1
            $org.name = $o.displayName; $org.id = $o.id
            $org.domain = (@($o.verifiedDomains) | Where-Object { $_.isInitial } | Select-Object -First 1).name

            Write-Step 'Reading administrative units'
            $usedAu = @($policies.adminUnits) + @($autoPolicies.adminUnits) + @($dlp.adminUnits) + @($retention.adminUnits) | Where-Object { $_ } | Select-Object -Unique
            $allAu = Get-GAll 'https://graph.microsoft.com/v1.0/directory/administrativeUnits?$select=id,displayName,description,membershipType,membershipRule,visibility&$top=999'
            $adminUnits = foreach ($au in $allAu) {
                $used = $usedAu -contains $au.id
                [pscustomobject][ordered]@{
                    id             = $au.id
                    name           = $au.displayName
                    description    = $au.description
                    membershipType = $au.membershipType
                    membershipRule = $au.membershipRule
                    used           = $used
                    # Member counts only for the units used by a policy (one call each)
                    users          = $(if ($used) { Get-UserCount "https://graph.microsoft.com/v1.0/directory/administrativeUnits/$($au.id)/members" } else { $null })
                }
            }
            foreach ($id in $usedAu) { if (-not ($allAu.id -contains $id)) { $warnings.Add("Administrative unit $id used by a policy was not found in Entra ID") } }
            Write-Host "    $(@($adminUnits).Count) administrative units ($(@($usedAu).Count) used by a policy)"

            Write-Step 'Resolving users and groups targeted by the policies'
            $names = @($policies | ForEach-Object { $_.exchange + $_.exchangeException + $_.groups + $_.groupsException }) | Where-Object { $_ -and $_.name -ne 'All' }
            $seen = @{}
            $principals = foreach ($n in $names) {
                $key = if ($n.id) { $n.id } else { $n.name }
                if ($seen.ContainsKey($key)) { continue }; $seen[$key] = 1
                $res = [ordered]@{ key = $key; name = $n.display; kind = $null; id = $null; mail = $null; users = $null; dynamic = $false; found = $false }
                $cands = @($n.id, $n.name) | Where-Object { $_ } | Select-Object -Unique
                foreach ($c in $cands) {
                    if ($res.found) { break }
                    $esc = $c.Replace("'", "''")
                    try {
                        if ($c -match '^[0-9a-f]{8}-([0-9a-f]{4}-){3}[0-9a-f]{12}$') {
                            try { $g = Invoke-G "https://graph.microsoft.com/v1.0/groups/$c`?`$select=id,displayName,mail,groupTypes,membershipRule" } catch { $g = $null }
                            if ($g) { $res.kind = 'group'; $res.id = $g.id; $res.name = $g.displayName; $res.mail = $g.mail; $res.dynamic = [bool]$g.membershipRule; $res.found = $true }
                            else { $u = Invoke-G "https://graph.microsoft.com/v1.0/users/$c`?`$select=id,displayName,userPrincipalName"; $res.kind = 'user'; $res.id = $u.id; $res.name = $u.displayName; $res.mail = $u.userPrincipalName; $res.found = $true }
                        } elseif ($c -match '@') {
                            $g = (Invoke-G "https://graph.microsoft.com/v1.0/groups?`$filter=mail eq '$esc' or proxyAddresses/any(p:p eq 'smtp:$esc')&`$select=id,displayName,mail,groupTypes,membershipRule&`$count=true").value | Select-Object -First 1
                            if ($g) { $res.kind = 'group'; $res.id = $g.id; $res.name = $g.displayName; $res.mail = $g.mail; $res.dynamic = [bool]$g.membershipRule; $res.found = $true }
                            else { $u = Invoke-G "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($c))?`$select=id,displayName,userPrincipalName"; $res.kind = 'user'; $res.id = $u.id; $res.name = $u.displayName; $res.mail = $u.userPrincipalName; $res.found = $true }
                        } else {
                            $g = (Invoke-G "https://graph.microsoft.com/v1.0/groups?`$filter=displayName eq '$esc'&`$select=id,displayName,mail,groupTypes,membershipRule").value | Select-Object -First 1
                            if ($g) { $res.kind = 'group'; $res.id = $g.id; $res.name = $g.displayName; $res.mail = $g.mail; $res.dynamic = [bool]$g.membershipRule; $res.found = $true }
                        }
                    } catch { }
                }
                if ($res.kind -eq 'group') { $res.users = Get-UserCount "https://graph.microsoft.com/v1.0/groups/$($res.id)/transitiveMembers" }
                elseif ($res.kind -eq 'user') { $res.users = 1 }
                else { $warnings.Add("Not resolved in Entra ID: $($n.display)") }
                [pscustomobject]$res
            }
            Write-Host "    $(@($principals).Count) users and groups"

            $org.users = $(try { Invoke-G 'https://graph.microsoft.com/v1.0/users/$count' -Count } catch { $null })

            # Sensitivity labels for groups & sites must be switched on in Entra ID (directory setting Group.Unified / EnableMIPLabels)
            try {
                $gs = @((Invoke-G 'https://graph.microsoft.com/v1.0/groupSettings').value) | Where-Object { $_.displayName -eq 'Group.Unified' } | Select-Object -First 1
                $mip = if ($gs) { (@($gs.values) | Where-Object { $_.name -eq 'EnableMIPLabels' } | Select-Object -First 1).value } else { 'notConfigured' }
                $tenantSettings = [ordered]@{ enableMIPLabels = "$mip" }
            } catch { $warnings.Add("Group settings not read: $($_.Exception.Message)") }

            # Coverage: Microsoft 365 groups (and their Teams and sites) by sensitivity label
            Write-Step 'Reading labels of Microsoft 365 groups and Teams (coverage)'
            try {
                $cov = [ordered]@{ groups = 0; teams = 0; unlabeled = 0; unlabeledTeams = 0; unlabeledPublic = 0; byLabel = @{} }
                $uri = "https://graph.microsoft.com/v1.0/groups?`$filter=groupTypes/any(c:c eq 'Unified')&`$select=id,assignedLabels,resourceProvisioningOptions,visibility&`$top=999"
                while ($uri) {
                    $r = Invoke-G $uri
                    foreach ($g in @($r.value)) {
                        $isTeam = @($g.resourceProvisioningOptions) -contains 'Team'
                        $cov.groups++; if ($isTeam) { $cov.teams++ }
                        $l = @($g.assignedLabels) | Select-Object -First 1
                        if (-not $l) { $cov.unlabeled++; if ($isTeam) { $cov.unlabeledTeams++ }; if ($g.visibility -eq 'Public') { $cov.unlabeledPublic++ }; continue }
                        $k = "$($l.labelId)"
                        if (-not $cov.byLabel.ContainsKey($k)) { $cov.byLabel[$k] = [ordered]@{ labelId = $k; name = "$($l.displayName)"; groups = 0; teams = 0; public = 0 } }
                        $cov.byLabel[$k].groups++; if ($isTeam) { $cov.byLabel[$k].teams++ }; if ($g.visibility -eq 'Public') { $cov.byLabel[$k].public++ }
                    }
                    $uri = $r.'@odata.nextLink'
                }
                $cov.byLabel = @($cov.byLabel.Values | ForEach-Object { [pscustomobject]$_ })
                $cov.at = (Get-Date).ToUniversalTime().ToString('o')
                $coverage = $cov
                Write-Host "    $($cov.groups) groups ($($cov.teams) Teams), $($cov.unlabeled) without label"
            } catch { $warnings.Add("Coverage of groups and Teams not read: $($_.Exception.Message)") }
        } catch {
            $graphOk = $false
            $warnings.Add("Microsoft Graph: $($_.Exception.Message)")
        }
    }
}

if ($EnrichFile -and $data.org -and -not $org.domain) { $org.domain = $data.org.domain }
if (-not $org.domain -and -not $EnrichFile) {
    try { $org.domain = (Get-OrganizationConfig -ErrorAction Stop).Name } catch { }
}

# ---------------------------------------------------------------- 3. JSON
$export = [ordered]@{
    tool         = 'purview-doc'
    kind         = 'sensitivity-labels'
    version      = $ToolVersion
    exportedAt   = $exportedAt
    exportedBy   = $(if ($EnrichFile) { $data.exportedBy } else { $UserPrincipalName })
    org          = $org
    graph        = $graphOk
    labels       = @($labels)
    policies     = @($policies)
    autoPolicies = @($autoPolicies)
    dlp          = @($dlp)
    retention    = @($retention)
    retentionLabels = @($retentionLabels)
    sits         = @($sits)
    policyConfig = $policyConfig
    activity     = $activity
    tenantSettings = $tenantSettings
    coverage     = $coverage
    adminUnits   = @($adminUnits)
    principals   = @($principals)
    warnings     = @($warnings)
}
if ($EnrichFile -and $data.aip) { $export.aip = $data.aip }
$export | ConvertTo-Json -Depth 14 | Set-Content -Path $OutFile -Encoding UTF8

Write-Host "`nDone: $OutFile" -ForegroundColor Green
if ($warnings.Count) { Write-Host "Warnings:" -ForegroundColor Yellow; $warnings | ForEach-Object { Write-Host "  - $_" -ForegroundColor Yellow } }
Write-Host "Open https://brahagou.github.io/purview-doc/ and load this file.`n"
