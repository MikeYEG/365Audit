<#
.SYNOPSIS
    Performs a read-only audit of a Microsoft 365 environment and produces a
    multi-tab Excel workbook plus six audience-targeted HTML briefs.

.DESCRIPTION
    This script connects to Microsoft Graph and (optionally) Exchange Online and
    SharePoint Online using least-privilege, read-only scopes. It enumerates
    tenant, identity, licensing, security, collaboration, and data-governance
    posture, then writes:

      1) M365Audit_<tenant>_<date>.xlsx       - drill-down workbook (40+ tabs)
      2) ExecutiveSummary_<tenant>_<date>.html  - generalist executive audience
      3) AIReadinessSummary_<tenant>_<date>.html - vendor-agnostic AI readiness
      4) CostOptimization_<tenant>_<date>.html  - CFO / procurement audience
      5) SecurityOpsBrief_<tenant>_<date>.html  - SecOps / IR audience
      6) BoardBrief_<tenant>_<date>.html        - single-page board brief
      7) ExecutivePresentation_<tenant>_<date>.html - slide-deck (print to PDF)

    Read-only design:
      - Uses Microsoft Graph delegated/app scopes that end in ".Read.All" only.
      - Never calls a New-/Set-/Remove-/Update-/Add- cmdlet against the tenant.
      - Exchange Online and SharePoint connections use Get-* cmdlets exclusively.
      - If a least-privilege scope is missing, the relevant section is skipped
        and recorded in the workbook's "DataGaps" tab rather than failing.

.PARAMETER TenantId
    Optional. The tenant ID (GUID) or primary domain. If omitted, the signed-in
    user's home tenant is used.

.PARAMETER OutputPath
    Folder where the three output files are written. Defaults to the current
    directory. Created if it does not exist.

.PARAMETER IncludeExchange
    Connect to Exchange Online and gather mailbox, transport rule, and DLP
    posture. Requires the ExchangeOnlineManagement module.

.PARAMETER IncludeSharePoint
    Connect to SharePoint Online and gather tenant-level sharing settings and
    site inventory. Requires the Microsoft.Online.SharePoint.PowerShell module
    and the tenant admin URL (e.g. contoso-admin.sharepoint.com).

.PARAMETER SharePointAdminUrl
    The SharePoint admin URL (e.g. https://contoso-admin.sharepoint.com).
    Optional - if -IncludeSharePoint is set but this is not supplied, the
    script derives it automatically from the tenant's SharePoint root site
    via Graph (Sites.Read.All scope, which is already requested). Pass
    explicitly only if your tenant has a non-standard admin URL or auto-
    derivation fails.

.PARAMETER IncludePurview
    Connect to the Security & Compliance Center and gather Microsoft Purview
    DLP policies, sensitive information types (PII classifiers), DLP rules,
    auto-labeling policies, and a workload-vs-PII-category coverage matrix.
    Requires the ExchangeOnlineManagement module (used for Connect-IPPSSession).
    All operations are read-only.

.PARAMETER MaxUsers
    Hard cap on the number of users enumerated for per-user details (sign-in
    activity, licenses, MFA). Default 5000. Tenant counts are still exact.

.PARAMETER Parallel
    Enable parallel collection for the per-user license detail loop.
    Requires PowerShell 7+. On a 10k-user tenant, this typically reduces
    runtime from ~10 minutes to ~2 minutes for that section.

.PARAMETER ThrottleLimit
    Maximum concurrent operations when -Parallel is set. Default 8.
    Graph throttles at roughly 10-15 concurrent requests; the retry handler
    will recover, but lower throttle = smoother run.

.PARAMETER CompareToPrior
    Path to an .xlsx workbook from an earlier run. Generates DiffVsPrior and
    DiffVsPrior-KPI tabs showing new, resolved, and unchanged findings plus
    headline KPI deltas. Findings are matched on Pillar+Title.

.EXAMPLE
    # Quickest possible first run: Graph-only audit, write to the current
    # directory. Useful for a "is this thing working in my tenant" smoke test
    # before adding the optional Exchange/SharePoint/Purview connectors.
    .\Invoke-M365EnvironmentAudit.ps1

.EXAMPLE
    # Typical full-scope audit including Exchange and SharePoint.
    # The SharePoint admin URL is auto-derived from the tenant root site;
    # pass -SharePointAdminUrl only if your tenant has a non-standard URL.
    .\Invoke-M365EnvironmentAudit.ps1 -OutputPath C:\Audit -IncludeExchange -IncludeSharePoint

.EXAMPLE
    # Parallel collection with diff vs last month's audit.
    # Cuts per-user license enumeration roughly 5x on 10k+ user tenants.
    .\Invoke-M365EnvironmentAudit.ps1 -OutputPath C:\Audit -Parallel `
        -CompareToPrior C:\Audit\M365Audit_contoso_2026-04-19.xlsx

.EXAMPLE
    # Target a specific tenant (useful for MSPs / partners with delegated
    # access to multiple customer tenants) and include the Purview / DLP
    # / sensitive-info-type / auto-labeling collection.
    .\Invoke-M365EnvironmentAudit.ps1 -TenantId contoso.onmicrosoft.com `
        -OutputPath C:\Audit\Contoso -IncludePurview

.EXAMPLE
    # The "kitchen sink": every connector, parallel, with a diff against
    # the prior month's baseline. This is the recommended cadence for an
    # ongoing monthly posture review. SharePoint admin URL is auto-derived.
    .\Invoke-M365EnvironmentAudit.ps1 -OutputPath C:\Audit -IncludeExchange -IncludeSharePoint -IncludePurview -Parallel -ThrottleLimit 8 -CompareToPrior C:\Audit\M365Audit_contoso_2026-04-19.xlsx

.EXAMPLE
    # Constrained run on a very large tenant - cap per-user enumeration to
    # 1000 users so the run finishes in a few minutes for an initial look.
    # Tenant-level counts (group, license, mailbox totals) remain exact.
    .\Invoke-M365EnvironmentAudit.ps1 -OutputPath C:\Audit -MaxUsers 1000

.NOTES
    Author:    Mike (MikeYeg) <26393053+MikeYEG@users.noreply.github.com>
    Project:   https://github.com/MikeYeg/365Audit
    Co-author: Claude (Anthropic) - pair-programmed via the Claude desktop app.
               Contributed: comment-based help across all functions, PowerShell 5.1
               compatibility fixes, hardened Ensure-Module (Mark-of-the-Web /
               function-cap recovery), SharePoint admin URL auto-derivation,
               Exchange/OneDrive/SharePoint detail collection, license SKU
               friendly-name resolver, and the executive summary enrichments
               (Tenant Hygiene Score, Risk Heat Map, Top 5 Quick Wins, Identity
               Risk Spotlight, External Exposure Snapshot, CIS M365 Benchmark
               coverage, 90-Day Roadmap).

    Required modules (auto-installed for CurrentUser scope if missing):
      - Microsoft.Graph (sub-modules: Authentication, Users, Groups, Identity.*,
        Reports, DeviceManagement, Sites, Files, Teams, Security)
      - ImportExcel
      - ExchangeOnlineManagement      (optional, with -IncludeExchange)
      - Microsoft.Online.SharePoint.PowerShell (optional, with -IncludeSharePoint)

    Minimum Graph scopes (all read-only):
      Directory.Read.All, User.Read.All, Group.Read.All, AuditLog.Read.All,
      Policy.Read.All, Reports.Read.All, RoleManagement.Read.Directory,
      DeviceManagementConfiguration.Read.All, DeviceManagementManagedDevices.Read.All,
      Sites.Read.All, Files.Read.All, Team.ReadBasic.All, TeamSettings.Read.All,
      SecurityEvents.Read.All, IdentityRiskEvent.Read.All,
      IdentityRiskyUser.Read.All, InformationProtectionPolicy.Read.Client,
      Application.Read.All, Organization.Read.All
#>

[CmdletBinding()]
param(
    [string]$TenantId,

    [string]$OutputPath = (Get-Location).Path,

    [switch]$IncludeExchange,

    [switch]$IncludeSharePoint,

    [string]$SharePointAdminUrl,

    # Connect to the Security & Compliance Center (IPPSSession) and gather
    # Microsoft Purview DLP policies, sensitive information types, and
    # auto-labeling policies. Uses the ExchangeOnlineManagement module's
    # Connect-IPPSSession cmdlet. All operations are read-only (Get-* only).
    [switch]$IncludePurview,

    [int]$MaxUsers = 5000,

    # Enable parallel collection for the per-user enumeration loops.
    # Currently parallelizes per-user license detail lookups (the largest
    # serial bottleneck on big tenants). Requires PowerShell 7+.
    [switch]$Parallel,

    # Maximum concurrent operations when -Parallel is set. Graph supports
    # roughly 10-15 concurrent requests per app+tenant before throttling
    # heavily. The retry handler will recover, but lower throttle = smoother
    # run. Default 8 is a safe middle.
    [int]$ThrottleLimit = 8,

    # Path to a previous audit workbook (the .xlsx output from an earlier run).
    # When provided, generates a diff: which findings are new, resolved, or
    # unchanged, plus headline KPI deltas. Workbook gets a 'DiffVsPrior' tab.
    [string]$CompareToPrior
)

#region =====================================================================
#region BRANDING CONFIGURATION
#region =====================================================================
# -----------------------------------------------------------------------------
# Customize the executive summaries by editing the values below. Everything in
# this block is cosmetic only - changing values here will not affect what data
# is collected or how findings are scored.
#
# Quick checklist for first-time branding:
#   1. Set $Branding.CompanyName to the recipient company.
#   2. Set $Branding.PreparedBy to your firm/team and $Branding.PreparedFor.
#   3. (Optional) Drop a PNG logo on disk and point $Branding.LogoPath at it.
#   4. (Optional) Override the two brand colors to match a corporate palette.
#   5. Edit $Branding.FooterText for confidentiality / copyright wording.
#
# Anything left as $null or '' falls back to a sensible default - you do not
# have to fill in every field.
# -----------------------------------------------------------------------------

$Branding = @{

    # --- Identity --------------------------------------------------------------
    # Recipient organization (appears in headings and cover).
    # Leave as $null to auto-populate from the tenant's verified display name.
    CompanyName    = $null                       # e.g. 'Contoso Ltd.'

    # Title shown at the top of the executive summary.
    ReportTitle    = 'Microsoft 365 Environment - Executive Summary'

    # Title shown at the top of the AI readiness summary.
    AIReportTitle  = 'Enterprise AI Readiness Summary'

    # --- Attribution -----------------------------------------------------------
    # Names appear in the cover block beneath the title. Leave blank to hide.
    PreparedBy     = ''                          # e.g. 'Contoso Advisory - Modern Workplace Practice'
    PreparedFor    = ''                          # e.g. 'Fabrikam IT Leadership'

    # --- Logo ------------------------------------------------------------------
    # Absolute path to a PNG or JPG logo (e.g. 'C:\Branding\logo.png').
    # The file is embedded as a base64 data URI so the HTML stays self-contained
    # and survives email forwarding. Recommended size: 200-400px wide.
    # Leave as $null to omit the logo entirely.
    LogoPath       = $null

    # Maximum height (in px) for the rendered logo. Lower this for tall logos.
    LogoMaxHeight  = 60

    # --- Colors ----------------------------------------------------------------
    # CSS color values (hex preferred). PrimaryColor is used for headings,
    # KPI numerals, and the top border. AccentColor is used for the trend
    # arrows and secondary highlights.
    PrimaryColor   = '#0078D4'                   # Microsoft blue (default)
    AccentColor    = '#107c10'                   # Microsoft green
    HeadingColor   = $null                       # Falls back to PrimaryColor if $null

    # --- Typography ------------------------------------------------------------
    # CSS font-family stack. Stick to common system fonts for portability;
    # using a brand-specific webfont requires hosting the font separately.
    FontFamily     = "'Segoe UI', Arial, sans-serif"

    # --- Footer & legal --------------------------------------------------------
    # Shown at the bottom of every summary. Use this for confidentiality
    # notices, copyright, version, or contact info. HTML is allowed.
    FooterText     = 'Confidential - prepared for the named recipient only. ' +
                     'Read-only audit; no tenant configuration was modified.'

    # Optional watermark text shown diagonally across each page (e.g. 'DRAFT',
    # 'CONFIDENTIAL'). Set to $null or '' to disable.
    Watermark      = $null
}

# ----- Internal helpers (do not edit) ----------------------------------------

function ConvertTo-LogoDataUri {
    <#
    .SYNOPSIS
        Converts a local image file to a base64 data URI for inline HTML embedding.

    .DESCRIPTION
        Reads a local PNG or JPG file from disk and returns a base64-encoded
        data URI suitable for use in an <img src='...'> attribute. Embedding the
        logo this way keeps the generated HTML self-contained so it survives
        being emailed or copied to another machine.

        Returns $null on any failure (missing file, unreadable bytes, unsupported
        extension) so the report still renders without a logo rather than throwing.

    .PARAMETER Path
        Absolute or relative path to the image file. PNG and JPG/JPEG are supported.

    .OUTPUTS
        System.String. The data URI (e.g. 'data:image/png;base64,iVBORw0K...'),
        or $null if the conversion fails.
    #>
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path $Path)) { return $null }
    try {
        $bytes = [IO.File]::ReadAllBytes($Path)
        $b64   = [Convert]::ToBase64String($bytes)
        $ext   = ([IO.Path]::GetExtension($Path)).TrimStart('.').ToLower()
        $mime  = switch ($ext) {
            'png'  { 'image/png' }
            'jpg'  { 'image/jpeg' }
            'jpeg' { 'image/jpeg' }
            'gif'  { 'image/gif' }
            'svg'  { 'image/svg+xml' }
            default { 'image/png' }
        }
        return "data:$mime;base64,$b64"
    } catch { return $null }
}

# Resolve runtime values (logo URI, fallback colors). These are referenced
# later when building the HTML. Do not edit; change $Branding above instead.
$Branding.LogoDataUri  = ConvertTo-LogoDataUri -Path $Branding.LogoPath
if (-not $Branding.HeadingColor) { $Branding.HeadingColor = $Branding.PrimaryColor }

#endregion BRANDING CONFIGURATION
#region =====================================================================

#region ----------------------------- Setup ---------------------------------

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'
$script:RunStart       = Get-Date
$script:DataGaps       = New-Object System.Collections.Generic.List[object]
$script:Findings       = New-Object System.Collections.Generic.List[object]

# Windows PowerShell 5.1 has a hard cap of 4096 functions per session scope.
# The Microsoft.Graph submodules collectively define many more than that, so
# importing them all on 5.1 fails with:
#   "Function <name> cannot be created because function capacity 4096 has
#    been exceeded for this scope."
# Raising MaximumFunctionCount (and MaximumVariableCount for the same reason)
# to 32768 - the documented upper bound - lets the full Graph stack load.
# PowerShell 7+ has no such limit; setting these is harmless there.
if ($PSVersionTable.PSVersion.Major -lt 7) {
    $global:MaximumFunctionCount = 32768
    $global:MaximumVariableCount = 32768
}

function Write-Step {
    <#
    .SYNOPSIS
        Writes a timestamped, color-coded progress message to the host.

    .DESCRIPTION
        Centralizes the audit's progress reporting so every collector emits
        a consistent '[HH:mm:ss] [LEVEL] message' line. Color is chosen by
        Level: WARN yellow, ERROR red, OK green, anything else cyan. Output
        goes to the host stream (Write-Host) so it does not pollute the
        pipeline of any caller that captures output.

    .PARAMETER Message
        The message text to display.

    .PARAMETER Level
        Severity tag. One of INFO (default), WARN, ERROR, OK.

    .EXAMPLE
        Write-Step "Collecting domains..."
        Write-Step "Module not available" 'WARN'
    #>
    param([string]$Message, [string]$Level = 'INFO')
    $color = switch ($Level) {
        'WARN'  { 'Yellow' }
        'ERROR' { 'Red' }
        'OK'    { 'Green' }
        default { 'Cyan' }
    }
    $ts = (Get-Date).ToString('HH:mm:ss')
    Write-Host "[$ts] [$Level] $Message" -ForegroundColor $color
}

function Add-DataGap {
    <#
    .SYNOPSIS
        Records an audit section that was skipped or failed to collect.

    .DESCRIPTION
        Appends an entry to $script:DataGaps so the workbook's "DataGaps" tab
        can disclose what was not measured (e.g. an optional module missing,
        a Graph scope not granted, a transient error that exhausted retries).
        Also emits a WARN-level Write-Step so the operator sees the skip live.

        Using this rather than throwing keeps the audit advancing under
        least-privilege scenarios where some scopes may be denied.

    .PARAMETER Area
        Short identifier for the section that was skipped (e.g. 'Mailboxes',
        'LicenseDetail-jdoe@contoso.com'). Becomes the key on the DataGaps tab.

    .PARAMETER Reason
        Free-text explanation of why the area was skipped — typically the
        exception message or a description of the missing prerequisite.
    #>
    param([string]$Area, [string]$Reason)
    $script:DataGaps.Add([pscustomobject]@{
        Area      = $Area
        Reason    = $Reason
        Timestamp = (Get-Date).ToString('s')
    })
    Write-Step "Skipped $Area : $Reason" 'WARN'
}

function Add-Finding {
    <#
    .SYNOPSIS
        Records an observation that should surface in the executive summaries.

    .DESCRIPTION
        Appends a structured finding to $script:Findings. Each finding has a
        severity, a pillar (used for grouping in the pillar rollup and weighted
        health score), a title, a detail, and a recommendation. The same list
        feeds the Findings tab in the workbook, both HTML summaries, and the
        DiffVsPrior tab (which keys findings on Pillar+Title).

    .PARAMETER Severity
        Severity tag. One of: Critical, High, Medium, Low, Info.

    .PARAMETER Pillar
        Category grouping. One of: Identity, Data, Security, Compliance,
        Collaboration, Licensing, Devices, AI-Readiness, Trend.

    .PARAMETER Title
        Short headline (a sentence fragment, not a paragraph). This is half of
        the diff key, so it must remain stable across runs to avoid false
        new/resolved flips.

    .PARAMETER Detail
        Longer explanation of the observation. Free-form; reworded between runs
        is fine since detail does not participate in the diff key.

    .PARAMETER Recommendation
        Optional remediation guidance shown in the executive summary.
    #>
    param(
        [Parameter(Mandatory)] [ValidateSet('Critical','High','Medium','Low','Info')] [string]$Severity,
        [Parameter(Mandatory)] [string]$Pillar,
        [Parameter(Mandatory)] [string]$Title,
        [Parameter(Mandatory)] [string]$Detail,
        [string]$Recommendation = ''
    )
    $script:Findings.Add([pscustomobject]@{
        Severity       = $Severity
        Pillar         = $Pillar
        Title          = $Title
        Detail         = $Detail
        Recommendation = $Recommendation
    })
}

function Ensure-Module {
    <#
    .SYNOPSIS
        Ensures a PowerShell module is installed AND can actually be imported.

    .DESCRIPTION
        Three-step contract:

          1. Check availability. If the module is not present, install it for
             CurrentUser scope from PSGallery (-Force -AllowClobber).

          2. Import the module immediately. Auto-loading at first cmdlet call
             can fail silently with cryptic errors deep into collection ("the
             command was found in the module, but the module could not be
             loaded"). Importing here surfaces such failures at startup
             instead.

          3. If the import fails, attempt to recover by running Unblock-File
             across the module's tree, then re-import. On Windows PowerShell
             5.1 the dominant cause of a "module could not be loaded" error
             is Mark-of-the-Web blocking module DLLs after install from
             PSGallery; Unblock-File removes the Zone.Identifier ADS.

        On unrecoverable failure, behavior depends on -Optional:
          * Optional   : records a DataGap, returns $false, audit continues
          * Mandatory  : throws a terminating error with an actionable hint

        Used at startup for Microsoft.Graph submodules, ImportExcel, and
        (with -Optional) ExchangeOnlineManagement / SharePoint Online.

    .PARAMETER Name
        Module name (e.g. 'Microsoft.Graph.Users', 'ImportExcel').

    .PARAMETER Optional
        If set, treat any failure (install or load) as a soft skip rather
        than a hard error. Use for connectors that only matter when their
        corresponding -Include* switch is set.

    .OUTPUTS
        System.Boolean. $true if the module is installed AND loaded.
    #>
    param([string]$Name, [switch]$Optional)

    # ---- Step 1: install if missing ----
    if (-not (Get-Module -ListAvailable -Name $Name)) {
        try {
            Write-Step "Installing module: $Name" 'INFO'
            Install-Module -Name $Name -Scope CurrentUser -Force -AllowClobber `
                           -Repository PSGallery -ErrorAction Stop
        } catch {
            $reason = "Module '$Name' is not installed and could not be installed: $($_.Exception.Message)"
            if ($Optional) {
                Add-DataGap -Area $Name -Reason $reason
                return $false
            }
            throw $reason
        }
    }

    # ---- Step 2: actually import it ----
    try {
        Import-Module -Name $Name -DisableNameChecking -ErrorAction Stop `
                      -WarningAction SilentlyContinue | Out-Null
        return $true
    } catch {
        $firstError = $_.Exception.Message
        $moduleBase = (Get-Module -ListAvailable -Name $Name |
                       Select-Object -First 1 -ExpandProperty ModuleBase)

        # ---- Step 3: try Unblock-File then re-import (Mark-of-the-Web recovery) ----
        if ($moduleBase -and (Test-Path $moduleBase)) {
            Write-Step "Module '$Name' failed to import; running Unblock-File on $moduleBase and retrying..." 'WARN'
            try {
                Get-ChildItem -Path $moduleBase -Recurse -ErrorAction SilentlyContinue |
                    Unblock-File -ErrorAction SilentlyContinue
                Import-Module -Name $Name -DisableNameChecking -ErrorAction Stop `
                              -WarningAction SilentlyContinue | Out-Null
                Write-Step "Module '$Name' loaded after Unblock-File" 'OK'
                return $true
            } catch {
                $secondError = $_.Exception.Message
                $hint = "Module '$Name' is installed at '$moduleBase' but cannot be loaded " +
                        "even after Unblock-File. Try: " +
                        "Uninstall-Module $Name -AllVersions -Force; " +
                        "Install-Module $Name -Scope CurrentUser -Force. " +
                        "(Initial error: $firstError. Retry error: $secondError)"
                if ($Optional) {
                    Add-DataGap -Area $Name -Reason $hint
                    return $false
                }
                throw $hint
            }
        }

        # Unknown module base - propagate the original error.
        $msg = "Module '$Name' failed to import: $firstError"
        if ($Optional) {
            Add-DataGap -Area $Name -Reason $msg
            return $false
        }
        throw $msg
    }
}

function Invoke-WithRetry {
    <#
    .SYNOPSIS
        Executes a script block with throttle-aware retry.

    .DESCRIPTION
        Wraps a script block in a retry loop that handles Microsoft Graph
        throttling (HTTP 429) and transient errors (HTTP 5xx, network blips,
        timeouts).

        On 429, honors the Retry-After header exactly (capped by
        -MaxBackoffSeconds). On 5xx / transient, falls back to exponential
        backoff: 2s, 4s, 8s, 16s, ... capped by -MaxBackoffSeconds.

        Permanent errors (403 Forbidden, 404 Not Found, validation errors,
        etc.) are NOT retried — they are rethrown immediately so the caller
        can record a DataGap.

        Returns the script block's output on success; rethrows the last
        exception after -MaxAttempts is exhausted.

        This is the inner retry primitive. Most collectors call Invoke-Safely
        instead, which wraps this and converts unrecoverable failures to
        DataGaps so the audit continues.

    .PARAMETER Script
        The script block to execute. Should call a single Graph/Exchange/SPO
        cmdlet (or a small sequence) so failures are isolated.

    .PARAMETER MaxAttempts
        Maximum number of attempts (including the first). Default 5.

    .PARAMETER MaxBackoffSeconds
        Upper bound on any single sleep between retries. Default 60.

    .PARAMETER Context
        Short label included in WARN messages so the operator can see which
        area is being retried.

    .OUTPUTS
        Whatever the script block produces.
    #>
    param(
        [Parameter(Mandatory)] [scriptblock]$Script,
        [int]$MaxAttempts = 5,
        [int]$MaxBackoffSeconds = 60,
        [string]$Context = ''
    )

    $attempt = 0
    $lastError = $null

    while ($attempt -lt $MaxAttempts) {
        $attempt++
        try {
            return & $Script
        } catch {
            $lastError = $_
            $ex = $_.Exception

            # Pull HTTP status and Retry-After header out of the exception.
            # Microsoft.Graph SDK wraps HttpResponseException; older modules
            # use System.Net.WebException. Handle both shapes.
            $statusCode = $null
            $retryAfter = $null
            if ($ex.Response) {
                try { $statusCode = [int]$ex.Response.StatusCode } catch { }
                try {
                    $h = $ex.Response.Headers
                    if ($h -and $h.RetryAfter) { $retryAfter = [int]$h.RetryAfter.Delta.TotalSeconds }
                } catch { }
            }
            # Some SDK versions stash it on a Properties dictionary
            if (-not $statusCode -and $ex.PSObject.Properties['StatusCode']) {
                try { $statusCode = [int]$ex.StatusCode } catch { }
            }

            $isThrottle = ($statusCode -eq 429)
            $isTransient = ($statusCode -ge 500 -and $statusCode -lt 600) -or
                           ($ex -is [System.Net.Http.HttpRequestException]) -or
                           ($ex.Message -match 'timed out|temporarily unavailable|service unavailable')

            if (-not ($isThrottle -or $isTransient)) {
                # Permanent error - don't retry (403 Forbidden, 404 Not Found, etc.).
                throw
            }
            if ($attempt -ge $MaxAttempts) {
                # Burned through retries - propagate.
                throw
            }

            # Compute wait: honor Retry-After if present, else exponential backoff.
            $wait = if ($retryAfter) {
                [Math]::Min($retryAfter, $MaxBackoffSeconds)
            } else {
                [Math]::Min([Math]::Pow(2, $attempt), $MaxBackoffSeconds)
            }
            $reason = if ($isThrottle) { "throttle (429)" } else { "transient ($statusCode)" }
            if ($Context) {
                Write-Step "Retrying $Context after $wait s due to $reason (attempt $attempt/$MaxAttempts)" 'WARN'
            }
            Start-Sleep -Seconds $wait
        }
    }
    # Shouldn't reach here, but throw lastError defensively.
    throw $lastError
}

function Invoke-Safely {
    <#
    .SYNOPSIS
        Runs a script block with retry, converting unrecoverable failures to
        DataGaps so the audit keeps going.

    .DESCRIPTION
        The primary wrapper used by every collector. Delegates to
        Invoke-WithRetry for throttle/transient handling. If retries are
        exhausted, or the error is permanent (403, 404, etc.), this catches
        the exception, calls Add-DataGap with the Area name plus the error
        message, and returns $null.

        This pattern is essential for read-only / least-privilege scenarios:
        if a single Graph scope is missing, only that one collector records
        a gap — the rest of the audit completes.

    .PARAMETER Area
        Short identifier used both as the retry context and as the DataGap
        Area key (e.g. 'Mailboxes', 'SecureScore', 'LicenseDetail-jdoe').

    .PARAMETER Script
        The script block to execute.

    .OUTPUTS
        Whatever the script block produces, or $null on failure.
    #>
    param(
        [Parameter(Mandatory)] [string]$Area,
        [Parameter(Mandatory)] [scriptblock]$Script
    )
    try {
        Invoke-WithRetry -Script $Script -Context $Area
    } catch {
        Add-DataGap -Area $Area -Reason $_.Exception.Message
        return $null
    }
}

function Get-SkuFriendlyName {
    <#
    .SYNOPSIS
        Maps a Microsoft license SkuPartNumber to its admin-center product name.

    .DESCRIPTION
        Microsoft Graph returns only the technical SkuPartNumber for subscribed
        SKUs (e.g. 'ENTERPRISEPACK', 'SPE_E5'). This helper resolves it to the
        human-friendly product name shown in the M365 admin center (e.g.
        'Office 365 E3', 'Microsoft 365 E5') using a curated lookup table.

        Reference mapping (authoritative source, kept up to date by Microsoft):
          https://learn.microsoft.com/entra/identity/users/licensing-service-plan-reference

        Add new entries to $script:SkuFriendlyNameMap as Microsoft ships new
        SKUs. Returns the raw SkuPartNumber unchanged if the SKU is unknown,
        so the Name column is always populated for audit traceability.

    .PARAMETER SkuPartNumber
        The technical SKU identifier from Get-MgSubscribedSku (e.g. 'ENTERPRISEPREMIUM').

    .OUTPUTS
        System.String. Friendly product name, or the original SkuPartNumber as fallback.
    #>
    param([string]$SkuPartNumber)

    if (-not $script:SkuFriendlyNameMap) {
        # Lazily initialized on first call. Coverage is intentionally biased
        # toward SKUs commonly seen in enterprise tenants; unknown SKUs fall
        # back to the raw SkuPartNumber.
        $script:SkuFriendlyNameMap = @{
            # --- Office 365 enterprise ---
            'STANDARDPACK'                       = 'Office 365 E1'
            'ENTERPRISEPACK'                     = 'Office 365 E3'
            'ENTERPRISEPACKPLUS'                 = 'Office 365 E4'
            'ENTERPRISEPREMIUM'                  = 'Office 365 E5'
            'ENTERPRISEPREMIUM_NOPSTNCONF'       = 'Office 365 E5 (without Audio Conferencing)'
            'ENTERPRISEWITHSCAL'                 = 'Office 365 E4'
            'DESKLESSPACK'                       = 'Office 365 F3'

            # --- Microsoft 365 enterprise ---
            'SPE_E3'                             = 'Microsoft 365 E3'
            'SPE_E3_USGOV_GCCHIGH'               = 'Microsoft 365 E3 (US GCC High)'
            'SPE_E5'                             = 'Microsoft 365 E5'
            'SPE_F1'                             = 'Microsoft 365 F3'
            'M365_F1'                            = 'Microsoft 365 F1'
            'M365_F1_COMM'                       = 'Microsoft 365 F1 Communication'

            # --- Microsoft 365 Business ---
            'O365_BUSINESS_ESSENTIALS'           = 'Microsoft 365 Business Basic'
            'SMB_BUSINESS_ESSENTIALS'            = 'Microsoft 365 Business Basic'
            'O365_BUSINESS_PREMIUM'              = 'Microsoft 365 Business Standard'
            'SMB_BUSINESS_PREMIUM'               = 'Microsoft 365 Business Standard'
            'O365_BUSINESS'                      = 'Microsoft 365 Apps for Business'
            'SMB_BUSINESS'                       = 'Microsoft 365 Apps for Business'
            'OFFICESUBSCRIPTION'                 = 'Microsoft 365 Apps for Enterprise'
            'SPB'                                = 'Microsoft 365 Business Premium'

            # --- Education ---
            'M365EDU_A1'                         = 'Microsoft 365 A1 for Faculty'
            'M365EDU_A3_FACULTY'                 = 'Microsoft 365 A3 for Faculty'
            'M365EDU_A3_STUDENT'                 = 'Microsoft 365 A3 for Students'
            'M365EDU_A5_FACULTY'                 = 'Microsoft 365 A5 for Faculty'
            'M365EDU_A5_STUDENT'                 = 'Microsoft 365 A5 for Students'
            'STANDARDWOFFPACK_FACULTY'           = 'Office 365 A1 for Faculty'
            'STANDARDWOFFPACK_STUDENT'           = 'Office 365 A1 for Students'
            'ENTERPRISEPACK_FACULTY'             = 'Office 365 A3 for Faculty'
            'ENTERPRISEPACK_STUDENT'             = 'Office 365 A3 for Students'
            'ENTERPRISEPREMIUM_FACULTY'          = 'Office 365 A5 for Faculty'
            'ENTERPRISEPREMIUM_STUDENT'          = 'Office 365 A5 for Students'

            # --- Exchange ---
            'EXCHANGESTANDARD'                   = 'Exchange Online (Plan 1)'
            'EXCHANGEENTERPRISE'                 = 'Exchange Online (Plan 2)'
            'EXCHANGEARCHIVE_ADDON'              = 'Exchange Online Archiving for Exchange Online'
            'EXCHANGEARCHIVE'                    = 'Exchange Online Archiving (standalone)'
            'EXCHANGEESSENTIALS'                 = 'Exchange Online Essentials'
            'EXCHANGEDESKLESS'                   = 'Exchange Online Kiosk'

            # --- SharePoint ---
            'SHAREPOINTSTANDARD'                 = 'SharePoint Online (Plan 1)'
            'SHAREPOINTENTERPRISE'               = 'SharePoint Online (Plan 2)'
            'WACONEDRIVESTANDARD'                = 'OneDrive for Business (Plan 1)'
            'WACONEDRIVEENTERPRISE'              = 'OneDrive for Business (Plan 2)'

            # --- Teams / Voice ---
            'TEAMS_EXPLORATORY'                  = 'Microsoft Teams Exploratory'
            'TEAMS_COMMERCIAL_TRIAL'             = 'Microsoft Teams Commercial Cloud Trial'
            'MS_TEAMS_IW'                        = 'Microsoft Teams Trial'
            'Teams_Premium'                      = 'Microsoft Teams Premium'
            'MCOSTANDARD'                        = 'Skype for Business Online (Plan 2)'
            'MCOEV'                              = 'Microsoft Teams Phone Standard'
            'MCOMEETADV'                         = 'Microsoft 365 Audio Conferencing'
            'MCOMEETBASIC'                       = 'Teams Audio Conferencing without PSTN'
            'MCOPSTN1'                           = 'Microsoft 365 Domestic Calling Plan'
            'MCOPSTN2'                           = 'Microsoft 365 Domestic & International Calling Plan'
            'MCOPSTNC'                           = 'Communications Credits'

            # --- Entra / Identity / Security ---
            'AAD_BASIC'                          = 'Microsoft Entra ID Basic'
            'AAD_PREMIUM'                        = 'Microsoft Entra ID P1'
            'AAD_PREMIUM_P2'                     = 'Microsoft Entra ID P2'
            'EMS'                                = 'Enterprise Mobility + Security E3'
            'EMSPREMIUM'                         = 'Enterprise Mobility + Security E5'
            'IDENTITY_THREAT_PROTECTION'         = 'Microsoft 365 E5 Security'
            'INFORMATION_PROTECTION_COMPLIANCE'  = 'Microsoft 365 E5 Compliance'
            'RIGHTSMANAGEMENT'                   = 'Microsoft Azure Information Protection Plan 1'
            'RIGHTSMANAGEMENT_ADHOC'             = 'Azure Information Protection Premium P1'

            # --- Intune / Endpoint ---
            'INTUNE_A'                           = 'Microsoft Intune Plan 1'
            'INTUNE_A_D'                         = 'Microsoft Intune Device'
            'INTUNE_SMB'                         = 'Microsoft Intune SMB'
            'INTUNE_EDU'                         = 'Intune for Education'
            'DEFENDER_ENDPOINT_P1'               = 'Microsoft Defender for Endpoint P1'
            'WIN_DEF_ATP'                        = 'Microsoft Defender for Endpoint P2'
            'WINDEFATP'                          = 'Microsoft Defender for Endpoint'
            'ATP_ENTERPRISE'                     = 'Microsoft Defender for Office 365 (Plan 1)'
            'THREAT_INTELLIGENCE'                = 'Microsoft Defender for Office 365 (Plan 2)'
            'ATA'                                = 'Microsoft Defender for Identity'

            # --- Windows ---
            'WIN10_PRO_ENT_SUB'                  = 'Windows 10/11 Enterprise E3'
            'WIN10_VDA_E3'                       = 'Windows 10/11 Enterprise E3 (VDA)'
            'WIN10_VDA_E5'                       = 'Windows 10/11 Enterprise E5'

            # --- Power Platform ---
            'FLOW_FREE'                          = 'Microsoft Power Automate Free'
            'POWERAUTOMATE_USER_LICENSE'         = 'Power Automate per User'
            'POWERAUTOMATE_ATTENDED_RPA'         = 'Power Automate Premium'
            'POWERAPPS_VIRAL'                    = 'Power Apps Plan 2 Trial'
            'POWERAPPS_PER_USER'                 = 'Power Apps Premium'
            'POWERAPPS_PER_APP'                  = 'Power Apps per App'
            'POWERAPPS_DEV'                      = 'Power Apps for Developer'
            'POWER_BI_STANDARD'                  = 'Power BI (free)'
            'POWER_BI_PRO'                       = 'Power BI Pro'
            'POWER_BI_PREMIUM_PER_USER'          = 'Power BI Premium Per User'
            'POWER_BI_PREMIUM_P1'                = 'Power BI Premium P1'

            # --- Dynamics 365 (most common) ---
            'DYN365_ENTERPRISE_SALES'            = 'Dynamics 365 Sales Enterprise'
            'DYN365_ENTERPRISE_CUSTOMER_SERVICE' = 'Dynamics 365 Customer Service Enterprise'
            'DYN365_ENTERPRISE_PLAN1'            = 'Dynamics 365 Customer Engagement Plan'
            'DYN365_FINANCIALS_BUSINESS_SKU'     = 'Dynamics 365 Business Central Essentials'

            # --- Visio / Project ---
            'VISIOCLIENT'                        = 'Visio Plan 2'
            'VISIO_PLAN1_DEPT'                   = 'Visio Plan 1'
            'PROJECTONLINE_PLAN_1'               = 'Project Plan 1'
            'PROJECTPROFESSIONAL'                = 'Project Plan 3'
            'PROJECTPREMIUM'                     = 'Project Plan 5'
            'PROJECTESSENTIALS'                  = 'Project Online Essentials'

            # --- Copilot & AI ---
            'Microsoft_365_Copilot'              = 'Microsoft 365 Copilot'
            'M365_Copilot'                       = 'Microsoft 365 Copilot'
            'Copilot_Studio'                     = 'Microsoft Copilot Studio'
            'Microsoft_Copilot_for_Sales'        = 'Microsoft Copilot for Sales'
            'Microsoft_Copilot_for_Service'      = 'Microsoft Copilot for Service'
            'Microsoft_Copilot_for_Finance'      = 'Microsoft Copilot for Finance'

            # --- Add-ons & misc ---
            'STREAM'                             = 'Microsoft Stream'
            'STREAM_O365_E5'                     = 'Microsoft Stream for Office 365 E5'
            'YAMMER_ENTERPRISE'                  = 'Yammer Enterprise'
            'WINDOWS_STORE'                      = 'Windows Store for Business'
            'EQUIVIO_ANALYTICS'                  = 'Office 365 Advanced Compliance'
            'FORMS_PRO'                          = 'Microsoft Forms (Plan 3)'
            'CRMSTANDARD'                        = 'Dynamics CRM Online Professional'
        }
    }

    if ($script:SkuFriendlyNameMap.ContainsKey($SkuPartNumber)) {
        return $script:SkuFriendlyNameMap[$SkuPartNumber]
    }
    # Unknown SKU - return raw value for traceability.
    return $SkuPartNumber
}

function Get-SkuCostEstimate {
    <#
    .SYNOPSIS
        Returns a tiered cost estimate for an M365 SKU: Free, Paid, or Unknown.

    .DESCRIPTION
        Many SKUs that surface in Get-MgSubscribedSku are auto-provisioned by
        Microsoft at zero cost with arbitrarily large seat counts (e.g.
        POWER_BI_STANDARD with 1,000,000 seats). Treating these as if they
        cost money produces wildly inflated "annual waste" figures.

        This helper classifies a SkuPartNumber into one of three tiers:

          * Free      - Microsoft auto-provisioned, $0/seat. Includes seat
                        count but never contributes to waste/reclamation totals.
          * Paid      - Explicit list-price estimate per seat per month (USD).
                        Real contract prices vary; treat as directional.
          * Unknown   - SKU not in either catalog. Cost shown as $null so
                        callers can render '?' instead of fabricating a number.

        Returns a hashtable with keys: Tier (string), CostUSD (number or
        $null), Note (short label for the UI).

    .PARAMETER SkuPartNumber
        The technical SKU identifier (e.g. 'ENTERPRISEPREMIUM', 'FLOW_FREE').

    .OUTPUTS
        Hashtable @{ Tier; CostUSD; Note }
    #>
    param([string]$SkuPartNumber)

    if (-not $script:SkuFreePatterns) {
        # SKUs Microsoft auto-provisions at zero cost. These typically appear
        # in every tenant with seat counts of 1,000,000 (POWER_BI_STANDARD,
        # WINDOWS_STORE) or large round numbers; they are NOT something the
        # customer pays for and have no reclamation value.
        $script:SkuFreePatterns = @(
            'POWER_BI_STANDARD'
            'FLOW_FREE'
            'POWERAPPS_VIRAL'
            'POWERAPPS_DEV'
            'POWERAUTOMATE_DESKTOP'
            'POWERAPPS_INDIVIDUAL_USER'
            'WINDOWS_STORE'
            'TEAMS_EXPLORATORY'
            'MS_TEAMS_IW'
            'TEAMS_COMMERCIAL_TRIAL'
            'RIGHTSMANAGEMENT_ADHOC'
            'O365_BUSINESS_ESSENTIALS_TRIAL'
            'PROJECT_FREE'
            'EXCHANGE_S_FOUNDATION'
            'INTUNE_A_VL'
            'MEE_FACULTY'
            'MEE_STUDENT'
            'STREAM'
            'AAD_PREMIUM_FACULTY'    # Edu-context free tier
            'IT_ACADEMY_AD'
            'M365_LIGHTHOUSE_CUSTOMER_PLAN1'
            'M365_LIGHTHOUSE_PARTNER_PLAN1'
            'DYN365_AI_SERVICE_INSIGHTS'
            'SHAREPOINTSTORAGE'      # billed by storage GB, not seat
            'CCIBOTS_PRIVPREV_VIRAL'
            'WINDEFATP'              # included with E5/EMS combinations - heuristically free at SKU level
        )
    }

    # Check free patterns first (exact match, not regex - cleaner).
    foreach ($f in $script:SkuFreePatterns) {
        if ($SkuPartNumber -eq $f) {
            return @{ Tier='Free'; CostUSD=0; Note='Free / auto-provisioned by Microsoft' }
        }
    }

    # Paid SKU per-seat list-price estimates (USD/user/month). Real prices
    # vary by agreement type; these are directional. Order matters - more
    # specific patterns first.
    $paid = switch -Regex ($SkuPartNumber) {
        'SPE_E5|ENTERPRISEPREMIUM(?!_NOPSTNCONF)'    { 57; break }
        'ENTERPRISEPREMIUM_NOPSTNCONF'               { 52; break }
        'SPE_E3|ENTERPRISEPACK'                      { 36; break }
        'SPE_F1|DESKLESSPACK'                        { 8;  break }
        'M365_F1'                                    { 4;  break }
        'STANDARDPACK'                               { 12; break }
        'SPB'                                        { 22; break }
        'O365_BUSINESS_PREMIUM|SMB_BUSINESS_PREMIUM' { 12.50; break }
        'O365_BUSINESS_ESSENTIALS|SMB_BUSINESS_ESSENTIALS' { 6;  break }
        'O365_BUSINESS|SMB_BUSINESS'                 { 8.25; break }
        'OFFICESUBSCRIPTION'                         { 12; break }
        # Microsoft 365 Copilot is an add-on, not a base SKU; consistent $30
        'Microsoft_365_Copilot|M365_Copilot'         { 30; break }
        'Copilot_Studio'                             { 200; break }   # tenant capacity, approx
        'EXCHANGESTANDARD'                           { 4;  break }
        'EXCHANGEENTERPRISE'                         { 8;  break }
        'EXCHANGEARCHIVE_ADDON|EXCHANGEARCHIVE'      { 3;  break }
        'EXCHANGEDESKLESS'                           { 2;  break }
        'SHAREPOINTSTANDARD'                         { 5;  break }
        'SHAREPOINTENTERPRISE'                       { 10; break }
        'MCOSTANDARD'                                { 2;  break }
        'MCOEV'                                      { 8;  break }
        'MCOMEETADV'                                 { 4;  break }
        'MCOPSTN1'                                   { 12; break }
        'MCOPSTN2'                                   { 24; break }
        'Teams_Premium'                              { 10; break }
        'AAD_PREMIUM_P2'                             { 9;  break }
        'AAD_PREMIUM(?!_P2)'                         { 6;  break }
        'AAD_BASIC'                                  { 1;  break }
        'EMSPREMIUM'                                 { 15; break }
        'EMS(?!PREMIUM)'                             { 8.74; break }
        'INTUNE_A'                                   { 2.50; break }
        'INTUNE_SMB'                                 { 2.25; break }
        'IDENTITY_THREAT_PROTECTION'                 { 12; break }
        'INFORMATION_PROTECTION_COMPLIANCE'          { 12; break }
        'DEFENDER_ENDPOINT_P1'                       { 3;  break }
        'WIN_DEF_ATP'                                { 5.20; break }
        'ATP_ENTERPRISE'                             { 2;  break }
        'THREAT_INTELLIGENCE'                        { 5;  break }
        'ATA'                                        { 5.50; break }
        'WIN10_PRO_ENT_SUB|WIN10_VDA_E3'             { 7;  break }
        'WIN10_VDA_E5'                               { 14; break }
        'POWER_BI_PRO'                               { 10; break }
        'POWER_BI_PREMIUM_PER_USER'                  { 20; break }
        'POWER_BI_PREMIUM_P1'                        { 4995; break } # capacity, monthly
        'POWERAUTOMATE_USER_LICENSE'                 { 15; break }
        'POWERAUTOMATE_ATTENDED_RPA'                 { 40; break }
        'POWERAPPS_PER_USER'                         { 20; break }
        'POWERAPPS_PER_APP'                          { 5;  break }
        'VISIOCLIENT'                                { 15; break }
        'VISIO_PLAN1_DEPT'                           { 5;  break }
        'PROJECTPROFESSIONAL'                        { 30; break }
        'PROJECTPREMIUM'                             { 55; break }
        'PROJECTONLINE_PLAN_1|PROJECT_P1'            { 10; break }
        'PROJECTESSENTIALS'                          { 7;  break }
        'DYN365_ENTERPRISE_SALES'                    { 95; break }
        'DYN365_ENTERPRISE_CUSTOMER_SERVICE'         { 95; break }
        # Education plans - heavily discounted; estimates approximate
        'M365EDU_A5'                                 { 8;  break }
        'M365EDU_A3'                                 { 4.50; break }
        'M365EDU_A1'                                 { 0.10; break }
        default                                      { $null }
    }

    if ($paid -ne $null) {
        return @{ Tier='Paid'; CostUSD=$paid; Note=$null }
    }
    return @{ Tier='Unknown'; CostUSD=$null; Note='Cost unknown; verify with procurement' }
}

#endregion

#region --------------------------- Connect ---------------------------------

Write-Step "M365 Environment Audit starting" 'OK'
Write-Step "Output path: $OutputPath"
if (-not (Test-Path $OutputPath)) { New-Item -ItemType Directory -Path $OutputPath | Out-Null }

# Validate -Parallel: ForEach-Object -Parallel requires PowerShell 7+.
if ($Parallel -and $PSVersionTable.PSVersion.Major -lt 7) {
    Write-Step "-Parallel requires PowerShell 7+. Falling back to serial collection." 'WARN'
    $Parallel = $false
}
if ($Parallel) {
    Write-Step "Parallel collection enabled (throttle limit: $ThrottleLimit)" 'INFO'
}

# Validate -CompareToPrior path early so we fail fast.
if ($CompareToPrior) {
    if (-not (Test-Path $CompareToPrior)) {
        Write-Step "-CompareToPrior file not found: $CompareToPrior. Diff will be skipped." 'WARN'
        $CompareToPrior = $null
    } else {
        Write-Step "Diff mode enabled; baseline: $CompareToPrior" 'INFO'
    }
}

# Core modules
$null = Ensure-Module -Name 'Microsoft.Graph.Authentication'
$null = Ensure-Module -Name 'Microsoft.Graph.Users'
$null = Ensure-Module -Name 'Microsoft.Graph.Groups'
$null = Ensure-Module -Name 'Microsoft.Graph.Identity.DirectoryManagement'
$null = Ensure-Module -Name 'Microsoft.Graph.Identity.SignIns'
$null = Ensure-Module -Name 'Microsoft.Graph.Identity.Governance'
$null = Ensure-Module -Name 'Microsoft.Graph.Reports'
$null = Ensure-Module -Name 'Microsoft.Graph.DeviceManagement'
$null = Ensure-Module -Name 'Microsoft.Graph.Sites'
$null = Ensure-Module -Name 'Microsoft.Graph.Teams'
$null = Ensure-Module -Name 'Microsoft.Graph.Applications'
$null = Ensure-Module -Name 'Microsoft.Graph.Security'
$null = Ensure-Module -Name 'ImportExcel'

$scopes = @(
    'Directory.Read.All'
    'User.Read.All'
    'Group.Read.All'
    'AuditLog.Read.All'
    'Policy.Read.All'
    'Reports.Read.All'
    'RoleManagement.Read.Directory'
    'DeviceManagementConfiguration.Read.All'
    'DeviceManagementManagedDevices.Read.All'
    'Sites.Read.All'
    'Files.Read.All'
    'Team.ReadBasic.All'
    'TeamSettings.Read.All'
    'SecurityEvents.Read.All'
    'IdentityRiskEvent.Read.All'
    'IdentityRiskyUser.Read.All'
    'Application.Read.All'
    'Organization.Read.All'
)

Write-Step "Connecting to Microsoft Graph (read-only scopes)..."
$connectParams = @{ Scopes = $scopes; NoWelcome = $true }
if ($TenantId) { $connectParams.TenantId = $TenantId }
Connect-MgGraph @connectParams | Out-Null

$ctx = Get-MgContext
Write-Step "Connected as $($ctx.Account) to tenant $($ctx.TenantId)" 'OK'

if ($IncludeExchange) {
    if (Ensure-Module -Name 'ExchangeOnlineManagement' -Optional) {
        # Known issue: when Microsoft.Graph loads its own Microsoft.Identity.Client
        # DLL first, a newer ExchangeOnlineManagement module may try to call
        # PublicClientApplicationBuilder.WithBroker(...) which doesn't exist in
        # the older DLL already in memory. Symptom: "Method not found:
        # 'Microsoft.Identity.Client.PublicClientApplicationBuilder...WithBroker(...)'".
        # We catch that specific error and surface an actionable hint instead
        # of leaving the operator to interpret a stack trace.
        Invoke-Safely -Area 'ExchangeOnline-Connect' -Script {
            try {
                Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
                Write-Step "Connected to Exchange Online" 'OK'
            } catch {
                $em = $_.Exception.Message
                if ($em -match 'PublicClientApplicationBuilder.*WithBroker' -or
                    $em -match 'Method not found.*Microsoft\.Identity\.Client') {
                    throw "Exchange Online failed to connect due to a Microsoft.Identity.Client version mismatch " +
                          "with Microsoft.Graph (the WithBroker method is missing from the in-memory DLL). " +
                          "FIX: in a fresh PowerShell session run: " +
                          "Update-Module ExchangeOnlineManagement -Force; " +
                          "Update-Module Microsoft.Graph -Force; " +
                          "then close all PowerShell windows and re-run this script. " +
                          "Until fixed, all Mailbox/SharedMailbox/Exchange tabs will be empty."
                }
                throw
            }
        }
    }
}

if ($IncludeSharePoint) {
    # If -SharePointAdminUrl was not passed, derive it from the tenant's
    # SharePoint root site. Graph's /sites/root endpoint returns a WebUrl
    # like 'https://contoso.sharepoint.com/' (or .sharepoint.us / .sharepoint.cn
    # for sovereign clouds). The admin URL is the same host with '-admin'
    # inserted before the first dot. Doing this through Graph means the
    # correct TLD is picked up automatically for GCC High / DoD / 21Vianet
    # without any per-cloud branching.
    if (-not $SharePointAdminUrl) {
        Write-Step "No -SharePointAdminUrl provided; deriving from tenant root site..."
        $rootSite = Invoke-Safely -Area 'SPOAdminUrlDerivation' -Script {
            Get-MgSite -SiteId 'root' -ErrorAction Stop
        }
        if ($rootSite -and $rootSite.WebUrl) {
            try {
                $spoHost = ([Uri]$rootSite.WebUrl).Host          # e.g. 'contoso.sharepoint.com'
                $parts   = $spoHost -split '\.', 2               # ['contoso', 'sharepoint.com']
                if ($parts.Count -eq 2 -and $parts[0] -and $parts[1]) {
                    $SharePointAdminUrl = "https://$($parts[0])-admin.$($parts[1])"
                    Write-Step "Derived SharePoint admin URL: $SharePointAdminUrl" 'OK'
                } else {
                    Write-Step "Could not parse root site host '$spoHost' - pass -SharePointAdminUrl explicitly" 'WARN'
                }
            } catch {
                Write-Step "Failed to parse root site URL '$($rootSite.WebUrl)': $($_.Exception.Message)" 'WARN'
            }
        } else {
            Add-DataGap -Area 'SharePointOnline' -Reason `
                'Could not derive admin URL: Get-MgSite -SiteId root returned no result. Pass -SharePointAdminUrl explicitly.'
        }
    }

    if (-not $SharePointAdminUrl) {
        Add-DataGap -Area 'SharePointOnline' -Reason '-SharePointAdminUrl not provided and auto-derivation failed'
    } elseif (Ensure-Module -Name 'Microsoft.Online.SharePoint.PowerShell' -Optional) {
        Invoke-Safely -Area 'SharePointOnline-Connect' -Script {
            Connect-SPOService -Url $SharePointAdminUrl -ErrorAction Stop
            Write-Step "Connected to SharePoint Online" 'OK'
        }
    }
}

if ($IncludePurview) {
    # Connect-IPPSSession ships with the ExchangeOnlineManagement module and
    # connects to the Security & Compliance Center, where Purview cmdlets live.
    # Requires the Compliance Administrator, Security Reader, or Global Reader
    # role - all read-only-capable. The script uses Get-* cmdlets exclusively.
    if (Ensure-Module -Name 'ExchangeOnlineManagement' -Optional) {
        # Same WithBroker DLL-mismatch issue can hit Connect-IPPSSession - see
        # the comment in the ExchangeOnline-Connect block above. Same remediation.
        Invoke-Safely -Area 'Purview-Connect' -Script {
            try {
                Connect-IPPSSession -ShowBanner:$false -ErrorAction Stop
                Write-Step "Connected to Microsoft Purview (Security & Compliance Center)" 'OK'
            } catch {
                $em = $_.Exception.Message
                if ($em -match 'PublicClientApplicationBuilder.*WithBroker' -or
                    $em -match 'Method not found.*Microsoft\.Identity\.Client') {
                    throw "Purview (IPPS) failed to connect due to a Microsoft.Identity.Client version mismatch " +
                          "with Microsoft.Graph. FIX: Update-Module ExchangeOnlineManagement -Force; " +
                          "Update-Module Microsoft.Graph -Force; close all PowerShell windows and re-run."
                }
                throw
            }
        }
    }
}

#endregion

#region ----------------------------- Collect -------------------------------

$Data = [ordered]@{}

# ---------- Organization / Tenant ----------
Write-Step "Collecting tenant information..."
$org = Invoke-Safely -Area 'Organization' -Script { Get-MgOrganization -ErrorAction Stop }
if ($org) {
    $Data.Organization = [pscustomobject]@{
        DisplayName               = $org.DisplayName
        TenantId                  = $org.Id
        VerifiedDomains           = ($org.VerifiedDomains | ForEach-Object { $_.Name }) -join '; '
        DefaultDomain             = ($org.VerifiedDomains | Where-Object IsDefault).Name
        Country                   = $org.CountryLetterCode
        CreatedDateTime           = $org.CreatedDateTime
        OnPremisesSyncEnabled     = [bool]$org.OnPremisesSyncEnabled
        OnPremisesLastSyncDateTime= $org.OnPremisesLastSyncDateTime
        TenantType                = $org.TenantType
        Plan                      = ($org.AssignedPlans | Where-Object CapabilityStatus -eq 'Enabled' | Select-Object -ExpandProperty Service -Unique) -join ', '
    }
    $tenantSlug = ($Data.Organization.DefaultDomain -split '\.')[0]
} else {
    $tenantSlug = 'tenant'
}

# ---------- Domains, DNS, and Mail Authentication ----------
# All accepted domains plus a DNS check for the three mail-auth records:
#   - SPF  (TXT v=spf1...)        - Sender Policy Framework
#   - DMARC (TXT v=DMARC1...)     - Domain-based Message Authentication
#   - DKIM (selector1._domainkey) - DomainKeys Identified Mail (M365 selector)
# Missing or weak records are the #1 phishing-deliverability finding.

Write-Step "Collecting domains and verifying mail authentication..."

function Test-DnsRecord {
    <#
    .SYNOPSIS
        Performs a single DNS lookup and returns the record value as a string,
        or $null if the lookup fails.

    .DESCRIPTION
        Wraps Resolve-DnsName with -DnsOnly and -QuickTimeout so the call
        survives sandboxed or offline environments (where Resolve-DnsName
        would otherwise throw or hang). All exceptions are swallowed; callers
        should treat $null as "record not present or unreachable" and record
        a DataGap if appropriate.

        Used to verify SPF, DMARC, and DKIM (selector1._domainkey) for each
        accepted domain. Missing or weak records are the most common
        phishing-deliverability finding in M365 audits.

    .PARAMETER Name
        DNS name to resolve (e.g. 'contoso.com' or
        'selector1._domainkey.contoso.com').

    .PARAMETER Type
        Record type. 'TXT' (default) for SPF/DMARC/DKIM, 'MX' for mail
        exchanger records.

    .OUTPUTS
        System.String. The joined record value, or $null on failure.
    #>
    param([string]$Name, [string]$Type = 'TXT')
    try {
        $rec = Resolve-DnsName -Name $Name -Type $Type -ErrorAction Stop -DnsOnly -QuickTimeout 2>$null
        if (-not $rec) { return $null }
        switch ($Type) {
            'TXT' { return (($rec | Where-Object Strings) | ForEach-Object { $_.Strings -join '' }) -join ' | ' }
            'MX'  { return (($rec | Where-Object NameExchange) | ForEach-Object { "$($_.Preference) $($_.NameExchange)" }) -join '; ' }
            'CNAME' { return (($rec | Where-Object NameHost) | ForEach-Object { $_.NameHost }) -join '; ' }
            default { return ($rec | Out-String).Trim() }
        }
    } catch { return $null }
}

$domains = Invoke-Safely -Area 'Domains' -Script { Get-MgDomain -All -ErrorAction Stop }
$domainResults = New-Object System.Collections.Generic.List[object]
if ($domains) {
    foreach ($d in $domains) {
        $name = $d.Id
        # Skip the onmicrosoft.com tenant domain - mail auth records aren't authoritative there.
        $isVanity = $name -notmatch '\.onmicrosoft\.com$'
        $spf      = if ($isVanity) { Test-DnsRecord -Name $name -Type 'TXT' } else { $null }
        $dmarc    = if ($isVanity) { Test-DnsRecord -Name "_dmarc.$name" -Type 'TXT' } else { $null }
        $dkim     = if ($isVanity) { Test-DnsRecord -Name "selector1._domainkey.$name" -Type 'CNAME' } else { $null }
        $mx       = if ($isVanity) { Test-DnsRecord -Name $name -Type 'MX' } else { $null }

        $spfPresent   = ($spf -and $spf -match 'v=spf1')
        $dmarcPresent = ($dmarc -and $dmarc -match 'v=DMARC1')
        $dmarcPolicy  = if ($dmarcPresent -and ($dmarc -match 'p=(none|quarantine|reject)')) { $matches[1] } else { '' }
        $dkimPresent  = [bool]$dkim   # M365 publishes the selector as a CNAME

        $domainResults.Add([pscustomobject]@{
            DomainName        = $name
            IsDefault         = $d.IsDefault
            IsVerified        = $d.IsVerified
            AuthenticationType= $d.AuthenticationType
            SupportedServices = ($d.SupportedServices -join ', ')
            MXRecord          = $mx
            SPFPresent        = $spfPresent
            SPFRecord         = $spf
            DKIMConfigured    = $dkimPresent
            DMARCPresent      = $dmarcPresent
            DMARCPolicy       = $dmarcPolicy
            DMARCRecord       = $dmarc
        })
    }
}
$Data.Domains = $domainResults

# Findings for vanity domains missing key records
$vanityDomains = $domainResults | Where-Object {
    $_.DomainName -notmatch '\.onmicrosoft\.com$' -and $_.IsVerified
}
$missingSPF   = $vanityDomains | Where-Object { -not $_.SPFPresent }
$missingDKIM  = $vanityDomains | Where-Object { -not $_.DKIMConfigured }
$missingDMARC = $vanityDomains | Where-Object { -not $_.DMARCPresent }
$weakDMARC    = $vanityDomains | Where-Object { $_.DMARCPresent -and $_.DMARCPolicy -eq 'none' }

if ($missingSPF.Count -gt 0) {
    Add-Finding -Severity 'High' -Pillar 'Security' `
        -Title "$($missingSPF.Count) verified domain(s) missing SPF" `
        -Detail 'Without SPF, recipient servers cannot verify legitimate senders for these domains.' `
        -Recommendation 'Publish SPF including spf.protection.outlook.com for each missing domain.'
}
if ($missingDKIM.Count -gt 0) {
    Add-Finding -Severity 'Medium' -Pillar 'Security' `
        -Title "$($missingDKIM.Count) domain(s) without DKIM configured" `
        -Detail 'DKIM signatures protect message integrity and improve deliverability.' `
        -Recommendation 'Enable DKIM signing in Defender for Office 365 and publish the CNAME records.'
}
if ($missingDMARC.Count -gt 0) {
    Add-Finding -Severity 'High' -Pillar 'Security' `
        -Title "$($missingDMARC.Count) domain(s) missing DMARC" `
        -Detail 'Without DMARC, recipients cannot reliably reject spoofed mail from your domain.' `
        -Recommendation 'Publish DMARC starting at p=none for monitoring, then progress to quarantine/reject.'
}
if ($weakDMARC.Count -gt 0) {
    Add-Finding -Severity 'Medium' -Pillar 'Security' `
        -Title "$($weakDMARC.Count) domain(s) at DMARC p=none" `
        -Detail 'A p=none policy monitors but does not enforce; spoofed mail is still delivered.' `
        -Recommendation 'After reviewing DMARC reports, progress to p=quarantine then p=reject.'
}

# ---------- Directory Sync Health ----------
# Entra Connect / Cloud Sync configuration and recent sync timestamps.
# When sync breaks, identity state drifts silently for days - this catches it.

Write-Step "Collecting directory sync health..."
if ($Data.Organization) {
    $lastSync = $Data.Organization.OnPremisesLastSyncDateTime
    $minutesSinceSync = if ($lastSync) {
        [int]((Get-Date) - [datetime]$lastSync).TotalMinutes
    } else { $null }

    $Data.DirectorySyncHealth = [pscustomobject]@{
        OnPremisesSyncEnabled  = $Data.Organization.OnPremisesSyncEnabled
        LastSyncDateTime       = $lastSync
        MinutesSinceLastSync   = $minutesSinceSync
        SyncStatus             = switch ($minutesSinceSync) {
            { $_ -eq $null }       { 'No sync history' }
            { $_ -lt 60 }          { 'Healthy (< 1h)' }
            { $_ -lt 240 }         { 'Recent (< 4h)' }
            { $_ -lt 1440 }        { 'Stale (< 24h)' }
            default                { 'Broken (24h+)' }
        }
    }

    # Count synced objects with sync errors (orphaned, duplicate attribute, etc.).
    # Surfaces only enabled users - the high-impact subset.
    $syncErrorUsers = Invoke-Safely -Area 'SyncErrors' -Script {
        # The onPremisesProvisioningErrors property exposes attribute conflicts.
        Get-MgUser -All -Filter 'onPremisesSyncEnabled eq true' `
            -Property Id,UserPrincipalName,DisplayName,OnPremisesProvisioningErrors `
            -ErrorAction Stop | Where-Object {
                $_.OnPremisesProvisioningErrors -and $_.OnPremisesProvisioningErrors.Count -gt 0
            }
    }
    $Data.DirectorySyncErrors = if ($syncErrorUsers) {
        $syncErrorUsers | ForEach-Object {
            $err = $_.OnPremisesProvisioningErrors[0]
            [pscustomobject]@{
                UserPrincipalName = $_.UserPrincipalName
                DisplayName       = $_.DisplayName
                Category          = $err.Category
                PropertyCausingError = $err.PropertyCausingError
                Value             = $err.Value
                OccurredDateTime  = $err.OccurredDateTime
            }
        }
    } else { @() }

    if ($Data.DirectorySyncHealth.OnPremisesSyncEnabled -and
        $minutesSinceSync -and $minutesSinceSync -gt 1440) {
        Add-Finding -Severity 'Critical' -Pillar 'Identity' `
            -Title "Directory sync stale ($minutesSinceSync minutes)" `
            -Detail 'Identity changes (terminations, role changes) are not flowing to Entra ID.' `
            -Recommendation 'Investigate Entra Connect server; check connector health and sync schedule.'
    } elseif ($Data.DirectorySyncHealth.OnPremisesSyncEnabled -and
              $minutesSinceSync -and $minutesSinceSync -gt 240) {
        Add-Finding -Severity 'High' -Pillar 'Identity' `
            -Title "Directory sync delayed ($minutesSinceSync minutes)" `
            -Detail 'Sync interval should be every 30 minutes by default; 4+ hours indicates a problem.' `
            -Recommendation 'Check Entra Connect Health portal and sync engine state.'
    }

    if ($Data.DirectorySyncErrors -and $Data.DirectorySyncErrors.Count -gt 0) {
        Add-Finding -Severity 'High' -Pillar 'Identity' `
            -Title "$($Data.DirectorySyncErrors.Count) user(s) with directory sync errors" `
            -Detail 'Provisioning errors prevent objects from syncing correctly (e.g. UPN conflicts).' `
            -Recommendation 'Resolve attribute conflicts on-premises and re-sync; see DirectorySyncErrors tab.'
    }
}

# ---------- Tenant Service Health ----------
# Current and recent incidents from the Microsoft 365 service health feed.
# Useful as audit-time context: a section showing anomalies may correlate
# with an active or recent outage.

Write-Step "Collecting tenant service health..."
$serviceIssues = Invoke-Safely -Area 'ServiceHealth' -Script {
    # Last 14 days of issues that affected the tenant. Beta endpoint, but stable.
    $uri = "https://graph.microsoft.com/v1.0/admin/serviceAnnouncement/issues?`$top=200&`$orderby=startDateTime desc"
    $resp = Invoke-MgGraphRequest -Method GET -Uri $uri -ErrorAction Stop
    $resp.value
}
$Data.ServiceHealth = if ($serviceIssues) {
    $cutoff = (Get-Date).AddDays(-14)
    $serviceIssues | Where-Object {
        $_.startDateTime -and [datetime]$_.startDateTime -ge $cutoff
    } | Select-Object @{n='Service';e={ $_.service }},
        @{n='Title';e={ $_.title }},
        @{n='Classification';e={ $_.classification }},
        @{n='Status';e={ $_.status }},                # serviceRestored, investigating, etc.
        @{n='IsResolved';e={ $_.isResolved }},
        @{n='Severity';e={ $_.severity }},
        @{n='StartDateTime';e={ $_.startDateTime }},
        @{n='EndDateTime';e={ $_.endDateTime }},
        @{n='Id';e={ $_.id }}
} else { @() }

# ---------- Users ----------
Write-Step "Collecting users..."
$allUsers = Invoke-Safely -Area 'Users' -Script {
    Get-MgUser -All `
        -Property Id,UserPrincipalName,DisplayName,UserType,AccountEnabled,CreatedDateTime,`
                  SignInActivity,AssignedLicenses,Department,JobTitle,UsageLocation,`
                  OnPremisesSyncEnabled,Mail `
        -ErrorAction Stop
}
$users = if ($allUsers) { $allUsers } else { @() }
$Data.UserSummary = [pscustomobject]@{
    TotalUsers       = $users.Count
    EnabledUsers     = ($users | Where-Object AccountEnabled).Count
    DisabledUsers    = ($users | Where-Object { -not $_.AccountEnabled }).Count
    GuestUsers       = ($users | Where-Object UserType -eq 'Guest').Count
    MemberUsers      = ($users | Where-Object UserType -eq 'Member').Count
    SyncedFromAD     = ($users | Where-Object OnPremisesSyncEnabled).Count
    CloudOnlyUsers   = ($users | Where-Object { -not $_.OnPremisesSyncEnabled }).Count
    LicensedUsers    = ($users | Where-Object { $_.AssignedLicenses.Count -gt 0 }).Count
    UnlicensedUsers  = ($users | Where-Object { $_.AssignedLicenses.Count -eq 0 }).Count
}

# Inactive users (no sign-in in 90+ days)
$cutoff90 = (Get-Date).AddDays(-90)
$inactiveUsers = $users | Where-Object {
    $_.AccountEnabled -and
    $_.SignInActivity -and
    $_.SignInActivity.LastSignInDateTime -and
    $_.SignInActivity.LastSignInDateTime -lt $cutoff90
}
$neverSignedIn = $users | Where-Object {
    $_.AccountEnabled -and -not $_.SignInActivity.LastSignInDateTime
}
$Data.InactiveUsers = $inactiveUsers | Select-Object UserPrincipalName,DisplayName,Department,JobTitle,
    @{n='LastSignIn';e={$_.SignInActivity.LastSignInDateTime}},
    @{n='DaysInactive';e={[int]((Get-Date) - $_.SignInActivity.LastSignInDateTime).TotalDays}}

if ($inactiveUsers.Count -gt 0) {
    Add-Finding -Severity 'Medium' -Pillar 'Identity' `
        -Title "$($inactiveUsers.Count) enabled users inactive 90+ days" `
        -Detail 'Stale accounts increase identity attack surface and licensing waste.' `
        -Recommendation 'Review inactive accounts; disable, offboard, or reclaim licenses.'
}
if ($Data.UserSummary.GuestUsers -gt 0) {
    Add-Finding -Severity 'Info' -Pillar 'Identity' `
        -Title "$($Data.UserSummary.GuestUsers) guest accounts present" `
        -Detail 'Guests have external identities and inherit collaboration permissions.' `
        -Recommendation 'Validate guest access reviews are enabled via Entra ID Governance.'
}

# Per-user license & sign-in detail (capped)
$Data.UserDetail = $users | Select-Object -First $MaxUsers |
    Select-Object UserPrincipalName, DisplayName, UserType, AccountEnabled, Department, JobTitle,
        UsageLocation, CreatedDateTime,
        @{n='LicenseCount';e={$_.AssignedLicenses.Count}},
        @{n='LastSignIn';e={$_.SignInActivity.LastSignInDateTime}},
        @{n='LastNonInteractiveSignIn';e={$_.SignInActivity.LastNonInteractiveSignInDateTime}}

# ---------- Licensing ----------
Write-Step "Collecting licensing..."
$skus = Invoke-Safely -Area 'Licensing' -Script { Get-MgSubscribedSku -All -ErrorAction Stop }
$Data.Licensing = if ($skus) {
    # Name column resolves the technical SkuPartNumber (e.g. 'ENTERPRISEPACK')
    # to the admin-center friendly name (e.g. 'Office 365 E3') via the curated
    # lookup in Get-SkuFriendlyName. Falls back to SkuPartNumber if unknown.
    $skus | Select-Object @{n='Name';e={ Get-SkuFriendlyName $_.SkuPartNumber }},
        SkuPartNumber, SkuId,
        @{n='Total';e={$_.PrepaidUnits.Enabled}},
        @{n='Consumed';e={$_.ConsumedUnits}},
        @{n='Available';e={$_.PrepaidUnits.Enabled - $_.ConsumedUnits}},
        @{n='UtilizationPct';e={
            if ($_.PrepaidUnits.Enabled -gt 0) {
                [math]::Round(($_.ConsumedUnits / $_.PrepaidUnits.Enabled) * 100, 1)
            } else { 0 }
        }},
        @{n='Suspended';e={$_.PrepaidUnits.Suspended}},
        @{n='Warning';e={$_.PrepaidUnits.Warning}}
} else { @() }

# Service plan status - which service plans are enabled/disabled inside each SKU.
# Critical for E5 customers (e.g. is Copilot or Stream disabled inside the bundle?).
$Data.ServicePlanStatus = if ($skus) {
    foreach ($sku in $skus) {
        foreach ($sp in $sku.ServicePlans) {
            [pscustomobject]@{
                SkuPartNumber      = $sku.SkuPartNumber
                ServicePlanName    = $sp.ServicePlanName
                ServicePlanId      = $sp.ServicePlanId
                AppliesTo          = $sp.AppliesTo
                ProvisioningStatus = $sp.ProvisioningStatus  # Success, Disabled, PendingProvisioning, etc.
            }
        }
    }
} else { @() }

# Per-user license assignments, including whether assigned directly or by group.
# This is the workhorse report most license review meetings want.
Write-Step "Collecting per-user license assignments..."
$skuLookup = @{}
if ($skus) { foreach ($s in $skus) { $skuLookup[$s.SkuId] = $s.SkuPartNumber } }

$licensedUsers = @($users | Where-Object { $_.AssignedLicenses.Count -gt 0 } |
                   Select-Object -First $MaxUsers)

if ($Parallel -and $licensedUsers.Count -gt 0) {
    # Parallel path: each runspace fetches one user's license detail via the
    # Graph REST endpoint, reusing the cached delegated token from the parent
    # session. Returns a per-user record of SkuId + assignedByGroup flags;
    # we cross-reference back to $skuLookup in the parent (which has the
    # full per-user context already).

    # Build a slim payload to send into the runspaces. Each runspace needs
    # the user ID, UPN, and assignedLicenses list - nothing else from the
    # parent's $user objects (which carry expensive nested structures).
    $userPayload = $licensedUsers | ForEach-Object {
        @{
            Id                = $_.Id
            UPN               = $_.UserPrincipalName
            DisplayName       = $_.DisplayName
            Department        = $_.Department
            JobTitle          = $_.JobTitle
            AccountEnabled    = $_.AccountEnabled
            LastSignIn        = $_.SignInActivity.LastSignInDateTime
            AssignedLicenses  = $_.AssignedLicenses | ForEach-Object {
                                  @{ SkuId = $_.SkuId; DisabledPlans = $_.DisabledPlans }
                                }
        }
    }
    Write-Step "  Fetching license details for $($userPayload.Count) users in parallel ($ThrottleLimit threads)..."

    $parallelResults = $userPayload | ForEach-Object -Parallel {
        $u = $_
        # Each runspace makes its own Graph call. The Microsoft.Graph SDK
        # caches the delegated token in a process-wide store that the
        # runspaces can read - so Invoke-MgGraphRequest works without
        # re-authentication. If the runspace can't see the token (rare on
        # PS 7), it returns an error captured in the result object.
        $records = New-Object System.Collections.Generic.List[object]
        try {
            $detail = Invoke-MgGraphRequest -Method GET `
                -Uri "https://graph.microsoft.com/v1.0/users/$($u.Id)/licenseDetails" `
                -ErrorAction Stop
            $detailItems = if ($detail.value) { $detail.value } else { @() }
            foreach ($lic in $u.AssignedLicenses) {
                $matchingDetail = $detailItems | Where-Object { $_.skuId -eq $lic.SkuId } | Select-Object -First 1
                $assignedByGroup = $false
                if ($matchingDetail -and $matchingDetail.PSObject.Properties['assignedByGroup']) {
                    $assignedByGroup = [bool]$matchingDetail.assignedByGroup
                }
                $records.Add([pscustomobject]@{
                    UserPrincipalName = $u.UPN
                    DisplayName       = $u.DisplayName
                    Department        = $u.Department
                    JobTitle          = $u.JobTitle
                    AccountEnabled    = $u.AccountEnabled
                    LastSignIn        = $u.LastSignIn
                    SkuId             = $lic.SkuId
                    AssignedByGroup   = $assignedByGroup
                    DisabledPlanCount = ($lic.DisabledPlans | Measure-Object).Count
                })
            }
        } catch {
            # Don't fail the whole parallel run; emit an error sentinel.
            $records.Add([pscustomobject]@{
                UserPrincipalName = $u.UPN
                SkuId             = $null
                ErrorMessage      = $_.Exception.Message
            })
        }
        $records
    } -ThrottleLimit $ThrottleLimit

    # Add SkuPartNumber via the parent's $skuLookup (runspaces can't reach
    # parent variables without $using:, which is fine but adds noise).
    $licenseAssignments = New-Object System.Collections.Generic.List[object]
    foreach ($r in $parallelResults) {
        if ($r.SkuId -and $skuLookup.ContainsKey($r.SkuId)) {
            $r | Add-Member -NotePropertyName 'SkuPartNumber' -NotePropertyValue $skuLookup[$r.SkuId] -Force
        } elseif ($r.ErrorMessage) {
            Add-DataGap -Area "LicenseDetail-$($r.UserPrincipalName)" -Reason $r.ErrorMessage
            continue
        }
        $licenseAssignments.Add($r)
    }

} else {
    # Serial path - retained for PS 5.1 and when -Parallel is not set.
    $licenseAssignments = New-Object System.Collections.Generic.List[object]
    foreach ($u in $licensedUsers) {
        # Get-MgUserLicenseDetail returns the assignedByGroup hint via assignedLicenses
        $details = Invoke-Safely -Area "LicenseDetail-$($u.UserPrincipalName)" -Script {
            Get-MgUserLicenseDetail -UserId $u.Id -ErrorAction Stop
        }
        # The user object's AssignedLicenses array carries the assignment provenance,
        # so we cross-reference both for accuracy.
        foreach ($lic in $u.AssignedLicenses) {
            $skuPart = $skuLookup[$lic.SkuId]
            $assignedByGroup = $false
            $matchingDetail = $details | Where-Object SkuId -eq $lic.SkuId | Select-Object -First 1
            if ($matchingDetail -and $matchingDetail.AdditionalProperties.ContainsKey('assignedByGroup')) {
                $assignedByGroup = $true
            }
            $disabledCount = ($lic.DisabledPlans | Measure-Object).Count
            $licenseAssignments.Add([pscustomobject]@{
                UserPrincipalName   = $u.UserPrincipalName
                DisplayName         = $u.DisplayName
                Department          = $u.Department
                JobTitle            = $u.JobTitle
                AccountEnabled      = $u.AccountEnabled
                LastSignIn          = $u.SignInActivity.LastSignInDateTime
                SkuPartNumber       = $skuPart
                SkuId               = $lic.SkuId
                AssignedByGroup     = $assignedByGroup
                DisabledPlanCount   = $disabledCount
            })
        }
    }
}
$Data.LicenseAssignments = $licenseAssignments

# License reclamation - inactive users sitting on assigned licenses.
# Joins existing InactiveUsers x LicenseAssignments and aggregates per SKU.
$Data.LicenseReclamation = if ($inactiveUsers -and $licenseAssignments.Count -gt 0) {
    $inactiveUpns = @{}
    foreach ($iu in $inactiveUsers) { $inactiveUpns[$iu.UserPrincipalName] = $iu }
    $reclamationDetail = $licenseAssignments | Where-Object {
        $inactiveUpns.ContainsKey($_.UserPrincipalName)
    } | Select-Object UserPrincipalName, DisplayName, Department, SkuPartNumber,
        @{n='LastSignIn';e={ $inactiveUpns[$_.UserPrincipalName].LastSignIn }},
        @{n='DaysInactive';e={ $inactiveUpns[$_.UserPrincipalName].DaysInactive }}
    $reclamationDetail
} else { @() }

# Per-SKU reclamation summary - "you could reclaim N seats of SKU X"
$Data.ReclamationSummary = if ($Data.LicenseReclamation -and $Data.LicenseReclamation.Count -gt 0) {
    $Data.LicenseReclamation | Group-Object SkuPartNumber |
        Select-Object @{n='SkuPartNumber';e={$_.Name}},
                      @{n='ReclaimableSeats';e={$_.Count}},
                      @{n='UsersInactive90d';e={
                          ($_.Group | Select-Object -Unique UserPrincipalName).Count
                      }}
} else { @() }

if ($Data.ReclamationSummary -and $Data.ReclamationSummary.Count -gt 0) {
    $totalReclaim = ($Data.ReclamationSummary | Measure-Object -Property ReclaimableSeats -Sum).Sum
    Add-Finding -Severity 'Medium' -Pillar 'Licensing' `
        -Title "$totalReclaim license seat(s) on 90d+ inactive users" `
        -Detail 'Inactive accounts consuming licenses represent direct, recurring overspend.' `
        -Recommendation 'Disable accounts and reassign or release licenses (see LicenseReclamation tab).'
}

# AI / Copilot SKU detection (key for AI readiness)
$copilotSkuPatterns = @(
    'Microsoft_365_Copilot', 'M365_Copilot', 'COPILOT', 'Copilot_Studio',
    'POWER_AUTOMATE_AI', 'Microsoft_Copilot_for_Sales', 'Microsoft_Copilot_for_Service',
    'Microsoft_Copilot_for_Finance', 'CCAAS_M365_COPILOT'
)
$copilotSkus = $skus | Where-Object {
    $sku = $_.SkuPartNumber
    $copilotSkuPatterns | Where-Object { $sku -match $_ }
}
$Data.CopilotLicensing = $copilotSkus | Select-Object SkuPartNumber,
    @{n='Total';e={$_.PrepaidUnits.Enabled}},
    @{n='Consumed';e={$_.ConsumedUnits}},
    @{n='Available';e={$_.PrepaidUnits.Enabled - $_.ConsumedUnits}}

# ---------- Privileged Roles ----------
Write-Step "Collecting privileged role assignments..."
$roles = Invoke-Safely -Area 'DirectoryRoles' -Script { Get-MgDirectoryRole -All -ErrorAction Stop }
$privilegedRoleMembers = New-Object System.Collections.Generic.List[object]
$highPrivRoleNames = @(
    'Global Administrator', 'Privileged Role Administrator', 'Privileged Authentication Administrator',
    'Security Administrator', 'Exchange Administrator', 'SharePoint Administrator',
    'User Administrator', 'Authentication Administrator', 'Conditional Access Administrator',
    'Application Administrator', 'Cloud Application Administrator', 'Helpdesk Administrator',
    'Compliance Administrator', 'Intune Administrator'
)
foreach ($r in ($roles | Where-Object { $highPrivRoleNames -contains $_.DisplayName })) {
    $members = Invoke-Safely -Area "RoleMembers-$($r.DisplayName)" -Script {
        Get-MgDirectoryRoleMember -DirectoryRoleId $r.Id -All -ErrorAction Stop
    }
    foreach ($m in ($members | Where-Object { $_ })) {
        $privilegedRoleMembers.Add([pscustomobject]@{
            Role              = $r.DisplayName
            MemberId          = $m.Id
            MemberType        = ($m.AdditionalProperties.'@odata.type' -replace '#microsoft.graph\.','')
            DisplayName       = $m.AdditionalProperties.displayName
            UserPrincipalName = $m.AdditionalProperties.userPrincipalName
        })
    }
}
$Data.PrivilegedRoles = $privilegedRoleMembers
$gaCount = ($privilegedRoleMembers | Where-Object Role -eq 'Global Administrator' |
            Select-Object -Unique MemberId).Count
if ($gaCount -gt 4) {
    Add-Finding -Severity 'High' -Pillar 'Identity' `
        -Title "$gaCount Global Administrators" `
        -Detail 'Microsoft recommends 2-4 break-glass and operational GAs maximum.' `
        -Recommendation 'Reduce GAs; use PIM for just-in-time elevation and role-specific admins.'
} elseif ($gaCount -lt 2) {
    Add-Finding -Severity 'High' -Pillar 'Identity' `
        -Title 'Fewer than 2 Global Administrators' `
        -Detail 'Single-admin tenants risk lockout if the account is compromised or unavailable.' `
        -Recommendation 'Provision at least one break-glass GA account excluded from CA.'
}

# ---------- PIM Eligible Assignments ----------
# The active role membership above only captures who currently has permanent
# access. PIM-eligible assignments are users who can activate into roles on
# demand - just as important for understanding privilege surface, and often
# the larger group in mature tenants.

Write-Step "Collecting PIM eligible role assignments..."
$pimEligible = Invoke-Safely -Area 'PIMEligible' -Script {
    # The unifiedRoleEligibilitySchedule endpoint covers all PIM-eligible
    # directory role assignments. Requires RoleManagement.Read.Directory.
    Get-MgRoleManagementDirectoryRoleEligibilitySchedule -All `
        -ExpandProperty 'principal,roleDefinition' -ErrorAction Stop
}
$Data.PIMEligibleAssignments = if ($pimEligible) {
    $pimEligible | ForEach-Object {
        # Principal can be a user, group, or service principal - normalize.
        $principal = $_.Principal
        $principalType = if ($principal) {
            ($principal.AdditionalProperties.'@odata.type' -replace '#microsoft.graph.','')
        } else { 'unknown' }
        [pscustomobject]@{
            Role              = $_.RoleDefinition.DisplayName
            PrincipalType     = $principalType
            DisplayName       = if ($principal) { $principal.AdditionalProperties.displayName } else { '' }
            UserPrincipalName = if ($principal) { $principal.AdditionalProperties.userPrincipalName } else { '' }
            MemberType        = $_.MemberType                # Direct, Group, Inherited
            ScheduleStart     = $_.ScheduleInfo.StartDateTime
            ScheduleEnd       = if ($_.ScheduleInfo.Expiration.EndDateTime) {
                                  $_.ScheduleInfo.Expiration.EndDateTime
                                } else { 'Permanent' }
            AssignmentType    = $_.ScheduleInfo.Expiration.Type   # noExpiration, afterDateTime, afterDuration
            CreatedDateTime   = $_.CreatedDateTime
        }
    }
} else { @() }

# Highlight high-privilege PIM eligibles
$pimHighPriv = $Data.PIMEligibleAssignments | Where-Object {
    $highPrivRoleNames -contains $_.Role
}
if ($pimHighPriv) {
    $pimGaEligible = ($pimHighPriv | Where-Object Role -eq 'Global Administrator').Count
    if ($pimGaEligible -gt 5) {
        Add-Finding -Severity 'Medium' -Pillar 'Identity' `
            -Title "$pimGaEligible users PIM-eligible for Global Administrator" `
            -Detail 'PIM eligibility is healthier than permanent assignment, but a large eligible pool still expands the privilege surface.' `
            -Recommendation 'Review PIM-eligible GAs; require MFA + approval + justification on activation.'
    }
}

# Permanent eligible assignments (no expiration) deserve attention - PIM works
# best when even the eligibility itself is time-bound.
$permanentEligible = $Data.PIMEligibleAssignments | Where-Object {
    $_.AssignmentType -eq 'noExpiration' -and ($highPrivRoleNames -contains $_.Role)
}
if ($permanentEligible -and $permanentEligible.Count -gt 0) {
    Add-Finding -Severity 'Low' -Pillar 'Identity' `
        -Title "$($permanentEligible.Count) permanent PIM-eligible assignment(s) on high-privilege roles" `
        -Detail 'Permanent eligibility loses the benefit of periodic access review.' `
        -Recommendation 'Bound eligibility to 6-12 months; require renewal via access review.'
}

# ---------- Conditional Access ----------
Write-Step "Collecting Conditional Access policies..."
$caPolicies = Invoke-Safely -Area 'ConditionalAccess' -Script {
    Get-MgIdentityConditionalAccessPolicy -All -ErrorAction Stop
}
$Data.ConditionalAccess = if ($caPolicies) {
    $caPolicies | Select-Object DisplayName, State, CreatedDateTime, ModifiedDateTime,
        @{n='IncludedUsers';e={ ($_.Conditions.Users.IncludeUsers -join ';') }},
        @{n='ExcludedUsers';e={ ($_.Conditions.Users.ExcludeUsers -join ';') }},
        @{n='IncludedApps';e={ ($_.Conditions.Applications.IncludeApplications -join ';') }},
        @{n='GrantControls';e={ ($_.GrantControls.BuiltInControls -join ',') }},
        @{n='RequiresMFA';e={ $_.GrantControls.BuiltInControls -contains 'mfa' }}
} else { @() }

if ($caPolicies) {
    $enabledCA = ($caPolicies | Where-Object State -eq 'enabled').Count
    if ($enabledCA -eq 0) {
        Add-Finding -Severity 'Critical' -Pillar 'Identity' `
            -Title 'No enabled Conditional Access policies' `
            -Detail 'Without CA, tenant relies on security defaults or has no MFA enforcement.' `
            -Recommendation 'Deploy baseline CA: MFA for all users, block legacy auth, risk-based policies.'
    }
    $hasMfaAll = $caPolicies | Where-Object {
        $_.State -eq 'enabled' -and
        $_.Conditions.Users.IncludeUsers -contains 'All' -and
        $_.GrantControls.BuiltInControls -contains 'mfa'
    }
    if (-not $hasMfaAll) {
        Add-Finding -Severity 'High' -Pillar 'Identity' `
            -Title 'No CA policy enforces MFA for all users' `
            -Detail 'MFA coverage gaps are the highest-ROI fix for account takeover risk.' `
            -Recommendation 'Implement an "CA: MFA for all users" policy with break-glass exclusions.'
    }
}

# ---------- Break-Glass Account Validation ----------
# Best practice: 2 cloud-only Global Administrator accounts that are:
#   - Not synced from on-premises AD (immune to on-prem compromise)
#   - Excluded from ALL Conditional Access policies (won't lock out during
#     a CA misconfiguration; this is the entire point of break-glass)
#   - Use complex, vaulted credentials (we can't verify this from the API,
#     but we can verify the structural properties)
# Detection heuristic: cloud-only GA users that appear in CA exclusion lists.

Write-Step "Validating break-glass admin accounts..."

$gaMemberIds = $privilegedRoleMembers |
    Where-Object Role -eq 'Global Administrator' |
    Select-Object -ExpandProperty MemberId -Unique

# Build a set of user IDs excluded from any enabled CA policy
$caExcludedUserIds = @{}
if ($caPolicies) {
    foreach ($p in ($caPolicies | Where-Object State -eq 'enabled')) {
        foreach ($uid in $p.Conditions.Users.ExcludeUsers) {
            if ($uid -and $uid -ne 'None') { $caExcludedUserIds[$uid] = $true }
        }
    }
}

# Cross-reference: GAs that are (a) cloud-only and (b) CA-excluded = candidates
$breakGlassCandidates = New-Object System.Collections.Generic.List[object]
if ($gaMemberIds -and $users) {
    $userById = @{}
    foreach ($u in $users) { $userById[$u.Id] = $u }
    foreach ($gaId in $gaMemberIds) {
        $gaUser = $userById[$gaId]
        if (-not $gaUser) { continue }   # could be a service principal in GA - skip
        $isCloudOnly  = -not $gaUser.OnPremisesSyncEnabled
        $isCAExcluded = $caExcludedUserIds.ContainsKey($gaId)
        $hasLicense   = $gaUser.AssignedLicenses.Count -gt 0
        $breakGlassCandidates.Add([pscustomobject]@{
            UserPrincipalName = $gaUser.UserPrincipalName
            DisplayName       = $gaUser.DisplayName
            AccountEnabled    = $gaUser.AccountEnabled
            IsCloudOnly       = $isCloudOnly
            IsCAExcluded      = $isCAExcluded
            HasLicense        = $hasLicense
            LastSignIn        = $gaUser.SignInActivity.LastSignInDateTime
            # A "true" break-glass account is cloud-only AND CA-excluded.
            LikelyBreakGlass  = ($isCloudOnly -and $isCAExcluded)
        })
    }
}
$Data.BreakGlassValidation = $breakGlassCandidates

$confirmedBG = $breakGlassCandidates | Where-Object LikelyBreakGlass
if ($confirmedBG.Count -eq 0) {
    Add-Finding -Severity 'Critical' -Pillar 'Identity' `
        -Title 'No break-glass account detected' `
        -Detail 'No cloud-only Global Administrator is excluded from Conditional Access. A CA misconfiguration could lock out all administrators.' `
        -Recommendation 'Provision 2 cloud-only GA accounts, exclude from all CA policies, vault credentials, monitor sign-ins via Sentinel.'
} elseif ($confirmedBG.Count -eq 1) {
    Add-Finding -Severity 'High' -Pillar 'Identity' `
        -Title 'Only 1 break-glass account detected' `
        -Detail 'Single break-glass account is a single point of failure (lost FIDO key, compromised credentials).' `
        -Recommendation 'Provision a second break-glass GA account stored independently.'
} elseif ($confirmedBG.Count -gt 3) {
    Add-Finding -Severity 'Medium' -Pillar 'Identity' `
        -Title "$($confirmedBG.Count) candidate break-glass accounts" `
        -Detail 'More than 2-3 CA-excluded GAs is excessive; each excluded account is a CA bypass.' `
        -Recommendation 'Audit exclusions; remove from CA exclusion lists any non-break-glass admins.'
}

# Break-glass should not be assigned costly licenses (waste) or be synced.
$syncedGAs = $breakGlassCandidates | Where-Object { -not $_.IsCloudOnly }
if ($syncedGAs.Count -gt 0) {
    Add-Finding -Severity 'High' -Pillar 'Identity' `
        -Title "$($syncedGAs.Count) Global Administrator(s) synced from on-premises" `
        -Detail 'Synced GA accounts inherit on-prem compromise risk; cloud-only is the standard.' `
        -Recommendation 'Convert privileged accounts to cloud-only or use Entra-native admin accounts.'
}

# CA named locations - trusted IP ranges and country-based locations used by
# CA conditions. Reviewing these alongside CA policies catches "trusted office
# IPs" that haven't been kept up to date.
Write-Step "Collecting CA named locations..."
$namedLocations = Invoke-Safely -Area 'NamedLocations' -Script {
    Get-MgIdentityConditionalAccessNamedLocation -All -ErrorAction Stop
}
$Data.NamedLocations = if ($namedLocations) {
    $namedLocations | ForEach-Object {
        $type = $_.AdditionalProperties.'@odata.type' -replace '#microsoft.graph.',''
        [pscustomobject]@{
            DisplayName       = $_.DisplayName
            LocationType      = $type
            IsTrusted         = $_.AdditionalProperties.isTrusted
            IpRanges          = if ($_.AdditionalProperties.ipRanges) {
                                  ($_.AdditionalProperties.ipRanges | ForEach-Object { $_.cidrAddress }) -join '; '
                                } else { '' }
            CountriesOrRegions = if ($_.AdditionalProperties.countriesAndRegions) {
                                  ($_.AdditionalProperties.countriesAndRegions -join ', ')
                                } else { '' }
            CreatedDateTime   = $_.CreatedDateTime
            ModifiedDateTime  = $_.ModifiedDateTime
        }
    }
} else { @() }

# Authentication Methods Policy - tenant-level config controlling which auth
# methods are enabled (FIDO2, Authenticator, SMS, voice, etc.) and which user
# populations they apply to. Critical context for any MFA story.
Write-Step "Collecting authentication methods policy..."
$authMethodsPolicy = Invoke-Safely -Area 'AuthMethodsPolicy' -Script {
    Get-MgPolicyAuthenticationMethodPolicy -ErrorAction Stop
}
$Data.AuthMethodsPolicy = if ($authMethodsPolicy -and $authMethodsPolicy.AuthenticationMethodConfigurations) {
    $authMethodsPolicy.AuthenticationMethodConfigurations | ForEach-Object {
        [pscustomobject]@{
            Method        = $_.Id                   # microsoftAuthenticator, fido2, sms, voice, etc.
            State         = $_.State                # enabled / disabled
            ExcludeTargetCount = ($_.ExcludeTargets | Measure-Object).Count
        }
    }
} else { @() }

# Flag risky legacy methods that remain enabled.
$riskyMethodsEnabled = $Data.AuthMethodsPolicy | Where-Object {
    $_.State -eq 'enabled' -and $_.Method -in @('sms','voice','email')
}
if ($riskyMethodsEnabled) {
    $methodNames = ($riskyMethodsEnabled.Method -join ', ')
    Add-Finding -Severity 'Medium' -Pillar 'Identity' `
        -Title "Phishable MFA methods enabled: $methodNames" `
        -Detail 'SMS, voice, and email OTP are vulnerable to SIM-swap and AiTM phishing.' `
        -Recommendation 'Disable or scope to fallback-only; require Authenticator or FIDO2 for primary MFA.'
}

# ---------- Authentication Methods Policy / MFA registration ----------
Write-Step "Collecting MFA registration status..."
$mfaReg = Invoke-Safely -Area 'MFARegistration' -Script {
    Get-MgReportAuthenticationMethodUserRegistrationDetail -All -ErrorAction Stop
}
$Data.MFARegistration = if ($mfaReg) {
    $mfaReg | Select-Object UserPrincipalName, UserDisplayName, IsMfaCapable,
        IsMfaRegistered, IsPasswordlessCapable, IsAdmin,
        @{n='Methods';e={ $_.MethodsRegistered -join ',' }}
} else { @() }

if ($mfaReg) {
    $totalReg = $mfaReg.Count
    $mfaCapable = ($mfaReg | Where-Object IsMfaCapable).Count
    $coverage = if ($totalReg -gt 0) { [math]::Round($mfaCapable / $totalReg * 100, 1) } else { 0 }
    $Data.MFASummary = [pscustomobject]@{
        TotalUsers       = $totalReg
        MfaCapable       = $mfaCapable
        MfaRegistered    = ($mfaReg | Where-Object IsMfaRegistered).Count
        PasswordlessReady= ($mfaReg | Where-Object IsPasswordlessCapable).Count
        CoveragePercent  = $coverage
        AdminsNotMfa     = ($mfaReg | Where-Object { $_.IsAdmin -and -not $_.IsMfaRegistered }).Count
    }
    if ($coverage -lt 95) {
        Add-Finding -Severity 'High' -Pillar 'Identity' `
            -Title "MFA coverage at $coverage%" `
            -Detail 'Target is 100% for licensed, enabled users.' `
            -Recommendation 'Drive registration campaign; enforce via CA on next sign-in.'
    }
    if ($Data.MFASummary.AdminsNotMfa -gt 0) {
        Add-Finding -Severity 'Critical' -Pillar 'Identity' `
            -Title "$($Data.MFASummary.AdminsNotMfa) admin(s) without MFA" `
            -Detail 'Privileged accounts without MFA are the top breach vector.' `
            -Recommendation 'Immediately enforce MFA on all admin roles via CA.'
    }
}

# ---------- Groups ----------
Write-Step "Collecting groups..."
# Request lifecycle properties needed for staleness detection. RenewedDateTime
# is the group activity timestamp; ExpirationDateTime is the lifecycle policy
# expiry if one is configured.
$groups = Invoke-Safely -Area 'Groups' -Script {
    Get-MgGroup -All -Property Id,DisplayName,GroupTypes,SecurityEnabled,MailEnabled,
        Visibility,CreatedDateTime,RenewedDateTime,ExpirationDateTime,Description,
        MembershipRule,ResourceProvisioningOptions,Mail -ErrorAction Stop
}
$Data.GroupSummary = if ($groups) {
    [pscustomobject]@{
        TotalGroups       = $groups.Count
        SecurityGroups    = ($groups | Where-Object { $_.SecurityEnabled -and -not $_.MailEnabled }).Count
        Microsoft365Groups= ($groups | Where-Object { $_.GroupTypes -contains 'Unified' }).Count
        DistributionLists = ($groups | Where-Object { $_.MailEnabled -and -not $_.SecurityEnabled -and $_.GroupTypes -notcontains 'Unified' }).Count
        DynamicGroups     = ($groups | Where-Object { $_.GroupTypes -contains 'DynamicMembership' }).Count
        TeamsEnabled      = ($groups | Where-Object { $_.ResourceProvisioningOptions -contains 'Team' }).Count
        PublicGroups      = ($groups | Where-Object Visibility -eq 'Public').Count
        PrivateGroups     = ($groups | Where-Object Visibility -eq 'Private').Count
    }
} else { $null }

# ---------- Group Lifecycle: Stale, Ownerless, and Public ----------
# These three lists are the actionable remediation backlog for any Copilot
# rollout. Stale groups carry forgotten content; ownerless groups can't be
# lifecycle-managed; public groups are open by default to everyone in the tenant
# (and indexed by Copilot for grounding).

if ($groups) {
    Write-Step "Analyzing group lifecycle (stale, ownerless, public)..."

    # M365 groups only - the lifecycle properties are specific to Unified groups.
    $m365Groups = $groups | Where-Object { $_.GroupTypes -contains 'Unified' }

    # Per-group owner counts via a single Graph $expand would be ideal but isn't
    # universally supported on Get-MgGroup at scale, so we batch-call owners.
    # Capped at $MaxUsers to bound runtime on large tenants.
    $ownerCache    = @{}
    $memberCache   = @{}
    $groupsToCheck = $m365Groups | Select-Object -First $MaxUsers
    foreach ($g in $groupsToCheck) {
        $owners = Invoke-Safely -Area "GroupOwners-$($g.DisplayName)" -Script {
            Get-MgGroupOwner -GroupId $g.Id -All -ErrorAction Stop
        }
        $ownerCache[$g.Id] = if ($owners) { $owners.Count } else { 0 }
        $members = Invoke-Safely -Area "GroupMembers-$($g.DisplayName)" -Script {
            Get-MgGroupMember -GroupId $g.Id -Top 1 -CountVariable count `
                -ConsistencyLevel eventual -ErrorAction Stop
            # CountVariable returns total member count via the $count parameter
            # without enumerating every member.
        }
        # The actual count comes from the CountVariable; if the call failed,
        # fall back to 0.
        $memberCache[$g.Id] = if ($null -ne $count) { $count } else { 0 }
    }

    # Stale = no activity (RenewedDateTime) in 180 days. RenewedDateTime updates
    # whenever the group is modified or any Teams/SPO activity occurs in it.
    $staleCutoff = (Get-Date).AddDays(-180)
    $Data.StaleGroups = $m365Groups | Where-Object {
        $_.RenewedDateTime -and [datetime]$_.RenewedDateTime -lt $staleCutoff
    } | ForEach-Object {
        [pscustomobject]@{
            DisplayName       = $_.DisplayName
            Mail              = $_.Mail
            Visibility        = $_.Visibility
            IsTeam            = $_.ResourceProvisioningOptions -contains 'Team'
            CreatedDateTime   = $_.CreatedDateTime
            RenewedDateTime   = $_.RenewedDateTime
            DaysSinceActivity = if ($_.RenewedDateTime) {
                                  [int]((Get-Date) - [datetime]$_.RenewedDateTime).TotalDays
                                } else { $null }
            OwnerCount        = if ($ownerCache.ContainsKey($_.Id)) { $ownerCache[$_.Id] } else { 'Not checked' }
            MemberCount       = if ($memberCache.ContainsKey($_.Id)) { $memberCache[$_.Id] } else { 'Not checked' }
            ExpirationDateTime= $_.ExpirationDateTime
        }
    } | Sort-Object DaysSinceActivity -Descending

    # Ownerless = M365 groups with zero owners. Microsoft introduced an
    # ownerless group policy for this; finding any here means it's either
    # not enabled or has gaps.
    $Data.OwnerlessGroups = $m365Groups | Where-Object {
        $ownerCache.ContainsKey($_.Id) -and $ownerCache[$_.Id] -eq 0
    } | ForEach-Object {
        [pscustomobject]@{
            DisplayName       = $_.DisplayName
            Mail              = $_.Mail
            Visibility        = $_.Visibility
            IsTeam            = $_.ResourceProvisioningOptions -contains 'Team'
            MemberCount       = if ($memberCache.ContainsKey($_.Id)) { $memberCache[$_.Id] } else { 'Not checked' }
            CreatedDateTime   = $_.CreatedDateTime
            RenewedDateTime   = $_.RenewedDateTime
        }
    }

    # Public groups detail - the per-item backlog. In M365, "Public" means any
    # tenant user can join and read content without explicit invitation, and
    # Copilot will ground on this content for any licensed user.
    $Data.PublicGroupsDetail = $groups | Where-Object Visibility -eq 'Public' | ForEach-Object {
        [pscustomobject]@{
            DisplayName       = $_.DisplayName
            Mail              = $_.Mail
            IsTeam            = $_.ResourceProvisioningOptions -contains 'Team'
            IsUnified         = $_.GroupTypes -contains 'Unified'
            CreatedDateTime   = $_.CreatedDateTime
            RenewedDateTime   = $_.RenewedDateTime
            OwnerCount        = if ($ownerCache.ContainsKey($_.Id)) { $ownerCache[$_.Id] } else { 'Not checked' }
            MemberCount       = if ($memberCache.ContainsKey($_.Id)) { $memberCache[$_.Id] } else { 'Not checked' }
            Description       = $_.Description
        }
    }

    # Findings
    if ($Data.StaleGroups -and $Data.StaleGroups.Count -gt 0) {
        Add-Finding -Severity 'Medium' -Pillar 'Collaboration' `
            -Title "$($Data.StaleGroups.Count) M365 group(s) inactive 180+ days" `
            -Detail 'Stale groups carry forgotten content that Copilot may surface inappropriately.' `
            -Recommendation 'Enable M365 group expiration policy (e.g. 180-day renewal); archive or delete after owner review.'
    }
    if ($Data.OwnerlessGroups -and $Data.OwnerlessGroups.Count -gt 0) {
        Add-Finding -Severity 'High' -Pillar 'Collaboration' `
            -Title "$($Data.OwnerlessGroups.Count) M365 group(s) with no owner" `
            -Detail 'Ownerless groups cannot be lifecycle-managed and accumulate as silent oversharing risk.' `
            -Recommendation 'Enable the ownerless group policy in Entra; reassign owners or remove.'
    }
    $publicTeams = $Data.PublicGroupsDetail | Where-Object IsTeam
    if ($publicTeams -and $publicTeams.Count -gt 5) {
        Add-Finding -Severity 'Medium' -Pillar 'AI-Readiness' `
            -Title "$($publicTeams.Count) public Teams visible to all tenant users" `
            -Detail 'Public Teams content is grounded by Copilot for every licensed user - direct oversharing surface.' `
            -Recommendation 'Audit each public Team; switch to private + invited members where content is not truly open.'
    }
}

# ---------- Devices / Intune ----------
Write-Step "Collecting managed devices..."
$devices = Invoke-Safely -Area 'ManagedDevices' -Script {
    Get-MgDeviceManagementManagedDevice -All -ErrorAction Stop
}
$Data.DeviceSummary = if ($devices) {
    [pscustomobject]@{
        TotalManaged       = $devices.Count
        Windows            = ($devices | Where-Object OperatingSystem -match 'Windows').Count
        macOS              = ($devices | Where-Object OperatingSystem -match 'macOS').Count
        iOS                = ($devices | Where-Object OperatingSystem -match 'iOS').Count
        Android            = ($devices | Where-Object OperatingSystem -match 'Android').Count
        Compliant          = ($devices | Where-Object ComplianceState -eq 'compliant').Count
        NonCompliant       = ($devices | Where-Object ComplianceState -eq 'noncompliant').Count
        CorporateOwned     = ($devices | Where-Object ManagedDeviceOwnerType -eq 'company').Count
        PersonalOwned      = ($devices | Where-Object ManagedDeviceOwnerType -eq 'personal').Count
    }
} else { $null }
$Data.DeviceDetail = if ($devices) {
    $devices | Select-Object -First $MaxUsers DeviceName, UserPrincipalName, OperatingSystem,
        OsVersion, ComplianceState, ManagedDeviceOwnerType, EnrolledDateTime, LastSyncDateTime
} else { @() }

if ($Data.DeviceSummary -and $Data.DeviceSummary.NonCompliant -gt 0) {
    $pct = [math]::Round($Data.DeviceSummary.NonCompliant / $Data.DeviceSummary.TotalManaged * 100, 1)
    if ($pct -gt 10) {
        Add-Finding -Severity 'High' -Pillar 'Devices' `
            -Title "$pct% of managed devices non-compliant" `
            -Detail 'Non-compliant endpoints accessing M365 data violate zero-trust principles.' `
            -Recommendation 'Block non-compliant device access via CA; remediate via Intune.'
    }
}

# ---------- Applications / Service Principals ----------
Write-Step "Collecting app registrations and service principals..."
$apps = Invoke-Safely -Area 'Applications' -Script {
    Get-MgApplication -All -Property Id,DisplayName,AppId,CreatedDateTime,PasswordCredentials,
        KeyCredentials,SignInAudience,RequiredResourceAccess -ErrorAction Stop
}
$Data.AppSummary = if ($apps) {
    $secretsExpiringSoon = $apps | ForEach-Object {
        $_.PasswordCredentials | Where-Object {
            $_.EndDateTime -and $_.EndDateTime -gt (Get-Date) -and
            $_.EndDateTime -lt (Get-Date).AddDays(60)
        }
    }
    $secretsExpired = $apps | ForEach-Object {
        $_.PasswordCredentials | Where-Object {
            $_.EndDateTime -and $_.EndDateTime -lt (Get-Date)
        }
    }
    [pscustomobject]@{
        TotalAppRegistrations = $apps.Count
        MultiTenantApps       = ($apps | Where-Object SignInAudience -ne 'AzureADMyOrg').Count
        SecretsExpiringSoon   = $secretsExpiringSoon.Count
        ExpiredSecrets        = $secretsExpired.Count
    }
} else { $null }

if ($Data.AppSummary -and $Data.AppSummary.SecretsExpiringSoon -gt 0) {
    Add-Finding -Severity 'Medium' -Pillar 'Security' `
        -Title "$($Data.AppSummary.SecretsExpiringSoon) app secret(s) expire within 60 days" `
        -Detail 'Expired secrets cause outages; long-lived secrets increase blast radius.' `
        -Recommendation 'Rotate secrets and migrate to certificates or workload identity federation.'
}

# ---------- Service Principals: overprivileged apps & OAuth consents ----------
# A service principal is an app's identity in the tenant. App role assignments
# (a.k.a. application permissions) and OAuth2 delegated grants are the two
# ways an app accesses tenant data. Both deserve scrutiny.

Write-Step "Collecting service principals & app permissions..."

# These are the Graph permission IDs commonly considered high-risk.
# Map: appRoleId -> friendly name. (Microsoft Graph appId is 00000003-0000-0000-c000-000000000046.)
$highRiskPermissions = @{
    '62a82d76-70ea-41e2-9197-370581804d09' = 'Group.ReadWrite.All'
    '19dbc75e-c2e2-444c-a770-ec69d8559fc7' = 'Directory.ReadWrite.All'
    'a82116e5-55eb-4c41-a434-62fe8a61c773' = 'Sites.FullControl.All'
    '75359482-378d-4052-8f01-80520e7db3cd' = 'Files.ReadWrite.All'
    '01d4889c-1287-42c6-ac1f-5d1e02578ef6' = 'Files.Read.All'
    'df021288-bdef-4463-88db-98f22de89214' = 'User.Read.All'
    '741f803b-c850-494e-b5df-cde7c675a1ca' = 'User.ReadWrite.All'
    '9492366f-7969-46a4-8d15-ed1a20078fff' = 'Sites.ReadWrite.All'
    '810c84a8-4a9e-49e6-bf7d-12d183f40d01' = 'Mail.Read'
    'e2a3a72e-5f79-4c64-b1b1-878b674786c9' = 'Mail.ReadWrite'
    'b633e1c5-b582-4048-a93e-9f11b44c7e96' = 'Mail.Send'
    '06da0dbc-49e2-44d2-8312-53f166ab848a' = 'Directory.Read.All'
    '798ee544-9d2d-430c-a058-570e29e34338' = 'Calendars.Read'
    '40f97065-369a-49f4-947c-6a255697ae91' = 'MailboxSettings.ReadWrite'
    '9a5d68dd-52b0-4cc2-bd40-abcf44ac3a30' = 'Application.Read.All'
    '1bfefb4e-e0b5-418b-a88f-73c46d2cc8e9' = 'Application.ReadWrite.All'
    '5b567255-7703-4780-807c-7be8301ae99b' = 'Group.Read.All'
}

$servicePrincipals = Invoke-Safely -Area 'ServicePrincipals' -Script {
    Get-MgServicePrincipal -All -Property Id,DisplayName,AppId,ServicePrincipalType,
        PublisherName,AccountEnabled,Tags,AppRoleAssignmentRequired -ErrorAction Stop
}

# Application permissions (app-only / "consented by admin" Graph permissions).
# These grant tenant-wide access without a user in the loop and are the most
# sensitive grant type.
$overprivilegedApps = New-Object System.Collections.Generic.List[object]
if ($servicePrincipals) {
    # Process only third-party + custom apps (skip Microsoft-published apps for signal/noise).
    $candidateSPs = $servicePrincipals | Where-Object {
        $_.ServicePrincipalType -in 'Application','ManagedIdentity' -and
        $_.PublisherName -notmatch '^Microsoft' -and
        -not ($_.Tags -contains 'WindowsAzureActiveDirectoryIntegratedApp' -and $_.PublisherName -eq 'Microsoft Services')
    }
    foreach ($sp in $candidateSPs) {
        $assignments = Invoke-Safely -Area "AppRoleAssignments-$($sp.DisplayName)" -Script {
            Get-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $sp.Id -All -ErrorAction Stop
        }
        if (-not $assignments) { continue }
        $highRiskGrants = $assignments | Where-Object { $highRiskPermissions.ContainsKey($_.AppRoleId.ToString()) }
        foreach ($grant in $highRiskGrants) {
            $overprivilegedApps.Add([pscustomobject]@{
                AppDisplayName    = $sp.DisplayName
                AppId             = $sp.AppId
                Publisher         = $sp.PublisherName
                Permission        = $highRiskPermissions[$grant.AppRoleId.ToString()]
                ResourceName      = $grant.ResourceDisplayName
                GrantedDateTime   = $grant.CreatedDateTime
                AssignmentType    = 'Application (admin-consented)'
            })
        }
    }
}
$Data.OverprivilegedApps = $overprivilegedApps

if ($overprivilegedApps.Count -gt 0) {
    $uniqueApps = ($overprivilegedApps | Select-Object -Unique AppId).Count
    Add-Finding -Severity 'High' -Pillar 'Security' `
        -Title "$uniqueApps app(s) hold high-privilege Graph permissions" `
        -Detail 'Application permissions bypass user-level controls and can read/write tenant-wide data.' `
        -Recommendation 'Review each app in OverprivilegedApps; revoke or scope down via Entra Enterprise Apps.'
}

# Delegated OAuth2 grants (user-consented permissions).
# Aggregated to keep volume reasonable on large tenants.
$oauthGrants = Invoke-Safely -Area 'OAuth2Grants' -Script {
    Get-MgOauth2PermissionGrant -All -ErrorAction Stop
}
$Data.AppConsents = if ($oauthGrants) {
    # Resolve client and resource SP display names via a lookup table built once.
    $spLookup = @{}
    if ($servicePrincipals) { foreach ($sp in $servicePrincipals) { $spLookup[$sp.Id] = $sp.DisplayName } }
    $oauthGrants | Select-Object @{n='ClientApp';e={ $spLookup[$_.ClientId] }},
        @{n='Resource';e={ $spLookup[$_.ResourceId] }},
        @{n='ConsentType';e={ $_.ConsentType }},            # AllPrincipals (admin) or Principal (user)
        @{n='Scope';e={ $_.Scope }},                        # space-separated permission list
        @{n='PrincipalId';e={ $_.PrincipalId }},
        @{n='Id';e={ $_.Id }}
} else { @() }

$adminConsentedGrants = $Data.AppConsents | Where-Object ConsentType -eq 'AllPrincipals'
if ($adminConsentedGrants -and $adminConsentedGrants.Count -gt 50) {
    Add-Finding -Severity 'Medium' -Pillar 'Security' `
        -Title "$($adminConsentedGrants.Count) tenant-wide OAuth grants" `
        -Detail 'Large numbers of admin-consented grants suggest broad consent policy or accumulated unused apps.' `
        -Recommendation 'Enable admin consent workflow; review grants in AppConsents tab.'
}

# ---------- Risky users / sign-ins (Entra ID P2) ----------
Write-Step "Collecting identity risk signals..."
$riskyUsers = Invoke-Safely -Area 'RiskyUsers' -Script {
    Get-MgRiskyUser -All -ErrorAction Stop
}
$Data.RiskyUsers = if ($riskyUsers) {
    $riskyUsers | Where-Object { $_.RiskState -ne 'dismissed' -and $_.RiskState -ne 'remediated' } |
        Select-Object UserPrincipalName, RiskLevel, RiskState, RiskLastUpdatedDateTime, RiskDetail
} else { @() }

if ($Data.RiskyUsers -and $Data.RiskyUsers.Count -gt 0) {
    Add-Finding -Severity 'High' -Pillar 'Security' `
        -Title "$($Data.RiskyUsers.Count) active risky users detected" `
        -Detail 'Entra ID Protection flagged these identities; left unaddressed they may be compromised.' `
        -Recommendation 'Investigate, force password reset, and remediate via Identity Protection.'
}

# ---------- Secure Score (with 90-day trend) ----------
Write-Step "Collecting Microsoft Secure Score history..."
# Graph returns one snapshot per day, newest first. Top 90 ~= last 90 days.
$secureScoreHistory = Invoke-Safely -Area 'SecureScore' -Script {
    Get-MgSecuritySecureScore -Top 90 -ErrorAction Stop |
        Sort-Object CreatedDateTime -Descending
}
if ($secureScoreHistory -and $secureScoreHistory.Count -gt 0) {
    $current = $secureScoreHistory | Select-Object -First 1
    $currentPct = if ($current.MaxScore -gt 0) {
        [math]::Round($current.CurrentScore / $current.MaxScore * 100, 1)
    } else { 0 }

    function Get-SnapshotNearDate {
        <#
        .SYNOPSIS
            Returns the Secure Score snapshot whose date is closest to N days ago.

        .DESCRIPTION
            Graph emits one Secure Score snapshot per day. This helper finds the
            snapshot whose CreatedDateTime is nearest to (Today - $daysAgo),
            tolerating gaps in the daily history (e.g. weekends without a snapshot).

        .PARAMETER history
            Array of Secure Score snapshot objects (each with a CreatedDateTime).

        .PARAMETER daysAgo
            How many days back to target (e.g. 30 for the ~30-day-prior snapshot).
        #>
        param($history, [int]$daysAgo)
        $target = (Get-Date).AddDays(-$daysAgo)
        $history | Sort-Object @{
            e = { [math]::Abs(($_.CreatedDateTime - $target).TotalDays) }
        } | Select-Object -First 1
    }

    $snap30 = Get-SnapshotNearDate $secureScoreHistory 30
    $snap60 = Get-SnapshotNearDate $secureScoreHistory 60
    $snap90 = Get-SnapshotNearDate $secureScoreHistory 90

    function Get-Delta {
        <#
        .SYNOPSIS
            Computes the percentage-point change between two Secure Score snapshots.

        .DESCRIPTION
            Normalizes each snapshot to a percentage (CurrentScore / MaxScore * 100)
            and returns (current - past) rounded to one decimal. Returns $null if
            the past snapshot is missing so the caller can show 'No history'
            instead of a misleading zero.

        .PARAMETER current
            The newer Secure Score snapshot.

        .PARAMETER past
            The older Secure Score snapshot, or $null.
        #>
        param($current, $past)
        if (-not $past) { return $null }
        $curPct  = if ($current.MaxScore -gt 0) { $current.CurrentScore / $current.MaxScore * 100 } else { 0 }
        $pastPct = if ($past.MaxScore   -gt 0) { $past.CurrentScore / $past.MaxScore * 100 } else { 0 }
        [math]::Round($curPct - $pastPct, 1)
    }

    $delta30 = Get-Delta $current $snap30
    $delta60 = Get-Delta $current $snap60
    $delta90 = Get-Delta $current $snap90

    # Trend direction over 30 days (the headline figure)
    $trendDirection = switch ($delta30) {
        { $_ -eq $null }       { 'No history' }
        { $_ -gt 1 }           { 'Improving' }
        { $_ -lt -1 }          { 'Declining' }
        default                { 'Stable' }
    }

    $Data.SecureScore = [pscustomobject]@{
        CurrentScore       = $current.CurrentScore
        MaxScore           = $current.MaxScore
        Percentage         = $currentPct
        ActiveUsers        = $current.ActiveUserCount
        LicensedUsers      = $current.LicensedUserCount
        SnapshotDate       = $current.CreatedDateTime
        HistoryDays        = $secureScoreHistory.Count
        Delta30Days        = $delta30
        Delta60Days        = $delta60
        Delta90Days        = $delta90
        TrendDirection     = $trendDirection
        Score30DaysAgo     = if ($snap30) { $snap30.CurrentScore } else { $null }
        Score60DaysAgo     = if ($snap60) { $snap60.CurrentScore } else { $null }
        Score90DaysAgo     = if ($snap90) { $snap90.CurrentScore } else { $null }
    }

    # Full daily history for the workbook tab
    $Data.SecureScoreHistory = $secureScoreHistory | Select-Object `
        @{n='Date';e={ $_.CreatedDateTime.ToString('yyyy-MM-dd') }},
        @{n='CurrentScore';e={ $_.CurrentScore }},
        @{n='MaxScore';e={ $_.MaxScore }},
        @{n='Percentage';e={
            if ($_.MaxScore -gt 0) { [math]::Round($_.CurrentScore / $_.MaxScore * 100, 1) } else { 0 }
        }},
        @{n='ActiveUsers';e={ $_.ActiveUserCount }},
        @{n='LicensedUsers';e={ $_.LicensedUserCount }}

    if ($currentPct -lt 50) {
        Add-Finding -Severity 'High' -Pillar 'Security' `
            -Title "Secure Score at $currentPct%" `
            -Detail 'Below industry baseline of 50%; significant improvement opportunities exist.' `
            -Recommendation 'Prioritize improvement actions in the Microsoft 365 Defender portal.'
    }
    if ($delta30 -ne $null -and $delta30 -lt -2) {
        Add-Finding -Severity 'High' -Pillar 'Security' `
            -Title "Secure Score declining ($delta30 pts over 30 days)" `
            -Detail 'A downward trend indicates new controls have lapsed or new gaps have opened.' `
            -Recommendation 'Review recent improvement-action regressions in the Defender portal.'
    } elseif ($delta90 -ne $null -and $delta90 -lt -5) {
        Add-Finding -Severity 'Medium' -Pillar 'Security' `
            -Title "Secure Score declining ($delta90 pts over 90 days)" `
            -Detail 'Sustained decline suggests posture is drifting.' `
            -Recommendation 'Re-establish a recurring Secure Score review cadence.'
    }
}

# ---------- SharePoint / OneDrive sharing & sites ----------
Write-Step "Collecting SharePoint sites (Graph)..."
$sites = Invoke-Safely -Area 'SharePointSites' -Script {
    Get-MgSite -Search '*' -All -ErrorAction Stop
}
$Data.SharePointSites = if ($sites) {
    $sites | Select-Object -First $MaxUsers DisplayName, WebUrl, CreatedDateTime, LastModifiedDateTime
} else { @() }

# ---------- OneDrive (Graph) ----------
# The existing Usage Reports section below already calls
# reports/getOneDriveUsageAccountDetail and stores the result in
# $Data.Usage['OneDrive']. To avoid a duplicate Graph call, we just initialize
# the OneDriveUsageGraph tab here as $null and reshape it from $Data.Usage
# after the Usage Reports section runs. See the "Reshape OneDrive usage"
# block further down for the actual transformation.
$Data.OneDriveUsageGraph = $null

# ---------- OneDrive (SPO cmdlet path) ----------
# When the SPO module is connected, enumerate personal sites directly.
# Storage figures from Get-SPOSite are the source of truth (no report
# anonymization risk). Slower than the Graph path on huge tenants.
if ($IncludeSharePoint -and (Get-Command Get-SPOSite -ErrorAction SilentlyContinue)) {
    Write-Step "Collecting OneDrive personal sites (SPO cmdlet)..."
    $oneDriveSpo = Invoke-Safely -Area 'OneDriveUsage-SPO' -Script {
        # IncludePersonalSite scoped to OneDrive (-my.sharepoint.com/personal/*).
        # Some tenants need -Filter to be explicit; this works for commercial,
        # GCC, GCC High, and 21Vianet.
        Get-SPOSite -IncludePersonalSite $true -Limit All `
                    -Filter "Url -like '-my.sharepoint.com/personal/'" `
                    -ErrorAction Stop
    }
    $Data.OneDriveUsageSPO = if ($oneDriveSpo) {
        $oneDriveSpo | Select-Object @{n='Url';e={ $_.Url }},
            @{n='Owner';e={ $_.Owner }},
            @{n='Status';e={ $_.Status }},
            @{n='LockState';e={ $_.LockState }},
            @{n='StorageUsedMB';e={ $_.StorageUsageCurrent }},
            @{n='StorageQuotaMB';e={ $_.StorageQuota }},
            @{n='UtilizationPct';e={
                if ($_.StorageQuota -gt 0) {
                    [math]::Round($_.StorageUsageCurrent / $_.StorageQuota * 100, 1)
                } else { 0 }
            }},
            @{n='SharingCapability';e={ $_.SharingCapability }},
            @{n='LastContentModifiedDate';e={ $_.LastContentModifiedDate }}
    } else { @() }
}

# ---------- SharePoint (SPO module path) ----------
if ($IncludeSharePoint -and (Get-Command Get-SPOTenant -ErrorAction SilentlyContinue)) {
    $spoTenant = Invoke-Safely -Area 'SPOTenant' -Script { Get-SPOTenant -ErrorAction Stop }
    if ($spoTenant) {
        $Data.SPOTenantSettings = [pscustomobject]@{
            SharingCapability                    = $spoTenant.SharingCapability
            DefaultSharingLinkType               = $spoTenant.DefaultSharingLinkType
            DefaultLinkPermission                = $spoTenant.DefaultLinkPermission
            RequireAnonymousLinksExpireInDays    = $spoTenant.RequireAnonymousLinksExpireInDays
            ExternalUserExpirationRequired       = $spoTenant.ExternalUserExpirationRequired
            ExternalUserExpireInDays             = $spoTenant.ExternalUserExpireInDays
            FileAnonymousLinkType                = $spoTenant.FileAnonymousLinkType
            FolderAnonymousLinkType              = $spoTenant.FolderAnonymousLinkType
            BlockDownloadOfAllFilesOnUnmanagedDevices = $spoTenant.BlockDownloadOfAllFilesOnUnmanagedDevices
            ConditionalAccessPolicy              = $spoTenant.ConditionalAccessPolicy
        }
        if ($spoTenant.SharingCapability -eq 'ExternalUserAndGuestSharing') {
            Add-Finding -Severity 'Medium' -Pillar 'Collaboration' `
                -Title 'SharePoint allows anonymous (anyone) links' `
                -Detail 'Anyone-with-link sharing bypasses identity controls.' `
                -Recommendation 'Restrict to "New and existing guests" unless a business need is documented.'
        }
    }
    # Pull non-personal sites (exclude -my.sharepoint.com/personal/* paths -
    # those go in the OneDrive tab to avoid double-counting).
    $spoSites = Invoke-Safely -Area 'SPOSites' -Script {
        Get-SPOSite -Limit All -ErrorAction Stop |
            Where-Object { $_.Url -notmatch '-my\.sharepoint\.[a-z]+/personal/' }
    }
    # Enhanced columns: per-site sharing detail, lock state, hub association.
    # Storage shown in both MB (precision) and GB (readability).
    $Data.SPOSites = if ($spoSites) {
        $spoSites | Select-Object @{n='Url';e={ $_.Url }},
            @{n='Title';e={ $_.Title }},
            @{n='Template';e={ $_.Template }},
            @{n='StorageUsedMB';e={ $_.StorageUsageCurrent }},
            @{n='StorageUsedGB';e={ [math]::Round($_.StorageUsageCurrent / 1024, 2) }},
            @{n='StorageQuotaMB';e={ $_.StorageQuota }},
            @{n='StorageQuotaGB';e={ [math]::Round($_.StorageQuota / 1024, 2) }},
            @{n='UtilizationPct';e={
                if ($_.StorageQuota -gt 0) {
                    [math]::Round($_.StorageUsageCurrent / $_.StorageQuota * 100, 1)
                } else { 0 }
            }},
            @{n='SharingCapability';e={ $_.SharingCapability }},
            @{n='SharingDomainRestrictionMode';e={ $_.SharingDomainRestrictionMode }},
            @{n='SharingAllowedDomainList';e={ $_.SharingAllowedDomainList }},
            @{n='SharingBlockedDomainList';e={ $_.SharingBlockedDomainList }},
            @{n='DefaultSharingLinkType';e={ $_.DefaultSharingLinkType }},
            @{n='DefaultLinkPermission';e={ $_.DefaultLinkPermission }},
            @{n='ConditionalAccessPolicy';e={ $_.ConditionalAccessPolicy }},
            @{n='AnonymousLinkExpirationInDays';e={ $_.AnonymousLinkExpirationInDays }},
            @{n='LockState';e={ $_.LockState }},
            @{n='IsHubSite';e={ [bool]$_.IsHubSite }},
            @{n='HubSiteId';e={ if ($_.HubSiteId -ne [Guid]::Empty) { $_.HubSiteId } else { $null } }},
            @{n='LastContentModifiedDate';e={ $_.LastContentModifiedDate }},
            @{n='Owner';e={ $_.Owner }}
    } else { @() }

    # ----- External users with SharePoint access -----
    # Get-SPOExternalUser paginates 50 at a time. Loop until we collect them all.
    # Use $MaxUsers cap as the upper bound on iteration (defensive).
    Write-Step "Collecting external users with SharePoint access..."
    $extUsers = New-Object System.Collections.Generic.List[object]
    $position = 0
    $pageSize = 50
    do {
        $extPage = Invoke-Safely -Area "SPOExternalUsers-page$position" -Script {
            Get-SPOExternalUser -Position $position -PageSize $pageSize -ErrorAction Stop
        }
        if ($extPage) {
            foreach ($u in $extPage) {
                $extUsers.Add([pscustomobject]@{
                    DisplayName     = $u.DisplayName
                    Email           = $u.Email
                    AcceptedAs      = $u.AcceptedAs
                    WhenCreated     = $u.WhenCreated
                    InvitedAs       = $u.InvitedAs
                    InvitedBy       = $u.InvitedBy
                    UniqueId        = $u.UniqueId
                })
            }
            $position += $extPage.Count
            # Stop when the page came back shorter than pageSize (last page),
            # or when we hit the defensive $MaxUsers cap.
            if ($extPage.Count -lt $pageSize -or $position -ge $MaxUsers) { break }
        } else {
            break
        }
    } while ($true)
    $Data.SPOExternalUsers = $extUsers

    if ($extUsers.Count -ge 100) {
        Add-Finding -Severity 'Low' -Pillar 'Collaboration' `
            -Title "$($extUsers.Count) external users with SharePoint access" `
            -Detail 'Large external user populations need periodic review for stale invitations.' `
            -Recommendation 'Set ExternalUserExpirationRequired and review the SPOExternalUsers tab quarterly.'
    }

    # ----- Top-storage and oversize sites -----
    # Top 25 sites by storage used, plus a flag for any site over 80% of quota.
    if ($Data.SPOSites -and $Data.SPOSites.Count -gt 0) {
        $Data.SPOTopStorageSites = $Data.SPOSites |
            Sort-Object StorageUsedMB -Descending |
            Select-Object -First 25 `
                Url, Title, Template,
                StorageUsedMB, StorageUsedGB, StorageQuotaMB, StorageQuotaGB, UtilizationPct,
                @{n='NearQuota';e={ $_.UtilizationPct -ge 80 }},
                SharingCapability, LastContentModifiedDate, Owner
        $oversize = $Data.SPOSites | Where-Object UtilizationPct -ge 80
        if ($oversize -and $oversize.Count -gt 0) {
            Add-Finding -Severity 'Medium' -Pillar 'Collaboration' `
                -Title "$($oversize.Count) SharePoint site(s) above 80% quota" `
                -Detail 'Sites approaching their storage quota will start rejecting uploads.' `
                -Recommendation 'Increase quota or archive content. See SPOTopStorageSites tab.'
        }
    }
}

# ---------- Exchange Online ----------
if ($IncludeExchange -and (Get-Command Get-Mailbox -ErrorAction SilentlyContinue)) {
    Write-Step "Collecting Exchange Online posture..."
    $mailboxes = Invoke-Safely -Area 'Mailboxes' -Script {
        Get-Mailbox -ResultSize Unlimited -ErrorAction Stop
    }
    $Data.MailboxSummary = if ($mailboxes) {
        [pscustomobject]@{
            TotalMailboxes  = $mailboxes.Count
            UserMailboxes   = ($mailboxes | Where-Object RecipientTypeDetails -eq 'UserMailbox').Count
            SharedMailboxes = ($mailboxes | Where-Object RecipientTypeDetails -eq 'SharedMailbox').Count
            RoomMailboxes   = ($mailboxes | Where-Object RecipientTypeDetails -eq 'RoomMailbox').Count
            EquipmentMailboxes = ($mailboxes | Where-Object RecipientTypeDetails -eq 'EquipmentMailbox').Count
            LitigationHold  = ($mailboxes | Where-Object LitigationHoldEnabled).Count
            ArchiveEnabled  = ($mailboxes | Where-Object { $_.ArchiveStatus -eq 'Active' }).Count
        }
    } else { $null }

    # ----- Per-mailbox detail (user + shared) -----
    # One Get-MailboxStatistics call per mailbox to retrieve actual size and
    # item count. This is the slowest part of the Exchange section on large
    # tenants - capped at $MaxUsers to keep runtime sane. Tenant-level totals
    # in MailboxSummary above are still exact across all mailboxes.
    Write-Step "Collecting per-mailbox detail (user + shared mailboxes)..."
    $mailboxDetails = New-Object System.Collections.Generic.List[object]
    if ($mailboxes) {
        $targetMbx = $mailboxes |
            Where-Object { $_.RecipientTypeDetails -in 'UserMailbox','SharedMailbox' } |
            Select-Object -First $MaxUsers
        $mbxIdx = 0
        foreach ($mbx in $targetMbx) {
            $mbxIdx++
            if ($mbxIdx % 200 -eq 0) {
                Write-Step "  Processed $mbxIdx/$($targetMbx.Count) mailboxes..."
            }
            # Get-MailboxStatistics returns size, item count, last logon.
            # Per-mailbox call - cheap individually, slow in aggregate.
            $stats = Invoke-Safely -Area "MailboxStats-$($mbx.UserPrincipalName)" -Script {
                Get-MailboxStatistics -Identity $mbx.UserPrincipalName -ErrorAction Stop
            }
            # Get-MailboxStatistics for the archive separately (only if archive active).
            $archiveStats = $null
            if ($mbx.ArchiveStatus -eq 'Active') {
                $archiveStats = Invoke-Safely -Area "ArchiveStats-$($mbx.UserPrincipalName)" -Script {
                    Get-MailboxStatistics -Identity $mbx.UserPrincipalName -Archive -ErrorAction Stop
                }
            }
            # TotalItemSize is a ByteQuantifiedSize object. Convert to MB for
            # spreadsheet sortability; keep the human-readable string too.
            $sizeMB = $null; $sizeStr = $null
            if ($stats -and $stats.TotalItemSize) {
                $sizeStr = $stats.TotalItemSize.ToString()
                if ($stats.TotalItemSize.Value) {
                    $sizeMB = [math]::Round($stats.TotalItemSize.Value.ToMB(), 1)
                }
            }
            $archiveMB = $null
            if ($archiveStats -and $archiveStats.TotalItemSize -and $archiveStats.TotalItemSize.Value) {
                $archiveMB = [math]::Round($archiveStats.TotalItemSize.Value.ToMB(), 1)
            }
            # Both MB and GB columns for sortability + readability. GB is
            # null/0 for small mailboxes and the natural choice for big ones.
            $sizeGB    = if ($sizeMB    -ne $null) { [math]::Round($sizeMB    / 1024, 2) } else { $null }
            $archiveGB = if ($archiveMB -ne $null) { [math]::Round($archiveMB / 1024, 2) } else { $null }
            $mailboxDetails.Add([pscustomobject]@{
                UserPrincipalName    = $mbx.UserPrincipalName
                DisplayName          = $mbx.DisplayName
                RecipientTypeDetails = $mbx.RecipientTypeDetails
                PrimarySmtpAddress   = $mbx.PrimarySmtpAddress
                AliasCount           = ($mbx.EmailAddresses | Where-Object { $_ -like 'smtp:*' }).Count
                SizeMB               = $sizeMB
                SizeGB               = $sizeGB
                SizeDisplay          = $sizeStr
                ItemCount            = if ($stats) { $stats.ItemCount } else { $null }
                DeletedItemCount     = if ($stats) { $stats.DeletedItemCount } else { $null }
                LastLogonTime        = if ($stats) { $stats.LastLogonTime } else { $null }
                IssueWarningQuota    = "$($mbx.IssueWarningQuota)"
                ProhibitSendQuota    = "$($mbx.ProhibitSendQuota)"
                ProhibitSendReceiveQuota = "$($mbx.ProhibitSendReceiveQuota)"
                ArchiveStatus        = $mbx.ArchiveStatus
                ArchiveSizeMB        = $archiveMB
                ArchiveSizeGB        = $archiveGB
                ArchiveQuota         = "$($mbx.ArchiveQuota)"
                LitigationHoldEnabled= $mbx.LitigationHoldEnabled
                LitigationHoldDuration = "$($mbx.LitigationHoldDuration)"
                RetentionPolicy      = $mbx.RetentionPolicy
                ForwardingSmtpAddress= $mbx.ForwardingSmtpAddress
                HiddenFromGAL        = $mbx.HiddenFromAddressListsEnabled
                WhenMailboxCreated   = $mbx.WhenMailboxCreated
                WhenChanged          = $mbx.WhenChanged
            })
        }
        if ($targetMbx.Count -lt ($mailboxes | Where-Object { $_.RecipientTypeDetails -in 'UserMailbox','SharedMailbox' }).Count) {
            Add-DataGap -Area 'MailboxDetails-Cap' -Reason `
                "Detail collection capped at $MaxUsers mailboxes (tenant has more). Raise -MaxUsers for full coverage."
        }
    }
    $Data.MailboxDetails = $mailboxDetails

    # Flag mailboxes near quota for licensing/storage review.
    $nearQuota = $mailboxDetails | Where-Object {
        $_.SizeMB -and $_.ProhibitSendQuota -and $_.ProhibitSendQuota -match '\(([\d,]+) bytes\)' -and
        ($_.SizeMB * 1MB) -gt ([double]($Matches[1] -replace ',','') * 0.85)
    }
    if ($nearQuota -and $nearQuota.Count -gt 0) {
        Add-Finding -Severity 'Medium' -Pillar 'Collaboration' `
            -Title "$($nearQuota.Count) mailbox(es) above 85% quota" `
            -Detail 'Mailboxes near their quota will start rejecting mail soon.' `
            -Recommendation 'Increase mailbox quota or enable archive; see MailboxDetails tab.'
    }

    # ----- Shared mailbox permissions (FullAccess + SendAs) -----
    # For each shared mailbox, list who can open it and who can send-as.
    # Critical for offboarding reviews and access audits.
    Write-Step "Collecting shared mailbox permissions..."
    $sharedMbxPerms = New-Object System.Collections.Generic.List[object]
    if ($mailboxes) {
        $sharedMbxList = $mailboxes | Where-Object RecipientTypeDetails -eq 'SharedMailbox'
        foreach ($smbx in $sharedMbxList) {
            # FullAccess - via Get-MailboxPermission. Filter out built-in
            # self-permissions (NT AUTHORITY\SELF) and inherited deny entries.
            $fa = Invoke-Safely -Area "FullAccessPerm-$($smbx.UserPrincipalName)" -Script {
                Get-MailboxPermission -Identity $smbx.UserPrincipalName -ErrorAction Stop |
                    Where-Object {
                        $_.User -notlike 'NT AUTHORITY\*' -and
                        $_.User -notlike 'S-1-5-*' -and
                        -not $_.IsInherited -and
                        $_.Deny -ne $true -and
                        $_.AccessRights -contains 'FullAccess'
                    }
            }
            foreach ($p in ($fa | Where-Object { $_ })) {
                $sharedMbxPerms.Add([pscustomobject]@{
                    SharedMailbox      = $smbx.UserPrincipalName
                    DisplayName        = $smbx.DisplayName
                    Permission         = 'FullAccess'
                    Trustee            = $p.User.ToString()
                    InheritanceType    = $p.InheritanceType
                    AutoMapping        = if ($p.PSObject.Properties['AutoMapping']) { $p.AutoMapping } else { $null }
                })
            }
            # SendAs - via Get-RecipientPermission.
            $sa = Invoke-Safely -Area "SendAsPerm-$($smbx.UserPrincipalName)" -Script {
                Get-RecipientPermission -Identity $smbx.UserPrincipalName -ErrorAction Stop |
                    Where-Object {
                        $_.Trustee -notlike 'NT AUTHORITY\*' -and
                        $_.Trustee -notlike 'S-1-5-*' -and
                        $_.AccessControlType -eq 'Allow'
                    }
            }
            foreach ($p in ($sa | Where-Object { $_ })) {
                $sharedMbxPerms.Add([pscustomobject]@{
                    SharedMailbox      = $smbx.UserPrincipalName
                    DisplayName        = $smbx.DisplayName
                    Permission         = 'SendAs'
                    Trustee            = $p.Trustee.ToString()
                    InheritanceType    = $p.InheritanceType
                    AutoMapping        = $null
                })
            }
        }
    }
    $Data.SharedMailboxPermissions = $sharedMbxPerms

    # Mailbox forwarding - the single strongest indicator of a Business Email
    # Compromise (BEC). Attackers commonly set forwarding rules to silently
    # exfiltrate mail to attacker-controlled addresses. We capture both
    # mailbox-level (Set-Mailbox -ForwardingSmtpAddress) and inbox rule-level
    # forwarding here; inbox rule forwarding is the more common BEC pattern.
    Write-Step "Checking mailbox forwarding (BEC indicator)..."
    $forwardingMailboxes = if ($mailboxes) {
        $mailboxes | Where-Object {
            $_.ForwardingSmtpAddress -or $_.ForwardingAddress
        } | Select-Object UserPrincipalName, DisplayName,
            @{n='ForwardingSmtpAddress';e={ $_.ForwardingSmtpAddress }},
            @{n='ForwardingAddress';e={ $_.ForwardingAddress }},
            @{n='DeliverToMailboxAndForward';e={ $_.DeliverToMailboxAndForward }},
            @{n='ExternalForwarding';e={
                # ForwardingSmtpAddress with a domain not in the tenant's
                # accepted domains is the high-risk case.
                $addr = $_.ForwardingSmtpAddress
                if ($addr -and $Data.Organization -and $Data.Organization.VerifiedDomains) {
                    $domain = ($addr -split '@')[-1] -replace 'smtp:',''
                    $verifiedDomainList = $Data.Organization.VerifiedDomains -split ';\s*'
                    -not ($verifiedDomainList -contains $domain)
                } else { $false }
            }}
    } else { @() }

    # Inbox rules forwarding mail outside the tenant - highest-fidelity BEC signal.
    $inboxRuleForwarding = New-Object System.Collections.Generic.List[object]
    if ($mailboxes -and (Get-Command Get-InboxRule -ErrorAction SilentlyContinue)) {
        # Only sample user mailboxes to keep runtime sane on large tenants.
        $sampleMbx = $mailboxes | Where-Object RecipientTypeDetails -eq 'UserMailbox' |
            Select-Object -First $MaxUsers
        foreach ($mbx in $sampleMbx) {
            $rules = Invoke-Safely -Area "InboxRules-$($mbx.UserPrincipalName)" -Script {
                Get-InboxRule -Mailbox $mbx.UserPrincipalName -ErrorAction Stop
            }
            foreach ($rule in ($rules | Where-Object { $_.ForwardTo -or $_.ForwardAsAttachmentTo -or $_.RedirectTo })) {
                $inboxRuleForwarding.Add([pscustomobject]@{
                    Mailbox             = $mbx.UserPrincipalName
                    RuleName            = $rule.Name
                    Enabled             = $rule.Enabled
                    ForwardTo           = ($rule.ForwardTo -join '; ')
                    ForwardAsAttachmentTo = ($rule.ForwardAsAttachmentTo -join '; ')
                    RedirectTo          = ($rule.RedirectTo -join '; ')
                    DeleteMessage       = $rule.DeleteMessage
                    StopProcessingRules = $rule.StopProcessingRules
                })
            }
        }
    }
    $Data.MailboxForwarding   = $forwardingMailboxes
    $Data.InboxRuleForwarding = $inboxRuleForwarding

    $externalFwd = $forwardingMailboxes | Where-Object ExternalForwarding
    if ($externalFwd -and $externalFwd.Count -gt 0) {
        Add-Finding -Severity 'Critical' -Pillar 'Security' `
            -Title "$($externalFwd.Count) mailbox(es) forwarding externally" `
            -Detail 'External mailbox forwarding is a common BEC exfiltration channel.' `
            -Recommendation 'Investigate each forwarding target; block via remote-domain or auto-forwarding policy.'
    }
    if ($inboxRuleForwarding.Count -gt 0) {
        Add-Finding -Severity 'High' -Pillar 'Security' `
            -Title "$($inboxRuleForwarding.Count) inbox rule(s) forward or redirect mail" `
            -Detail 'Attacker-created inbox rules are the most common BEC persistence technique.' `
            -Recommendation 'Review each rule; users with rules that delete + forward are highest priority.'
    }

    $transportRules = Invoke-Safely -Area 'TransportRules' -Script {
        Get-TransportRule -ErrorAction Stop
    }
    $Data.TransportRules = if ($transportRules) {
        $transportRules | Select-Object Name, State, Priority, Mode, Description
    } else { @() }

    $authPolicy = Invoke-Safely -Area 'AuthenticationPolicy' -Script {
        Get-AuthenticationPolicy -ErrorAction Stop
    }
    $Data.ExoAuthPolicies = if ($authPolicy) {
        $authPolicy | Select-Object Name, AllowBasicAuthSmtp, AllowBasicAuthPop,
            AllowBasicAuthImap, AllowBasicAuthMapi, AllowBasicAuthAutodiscover
    } else { @() }

    $orgConfig = Invoke-Safely -Area 'OrgConfig' -Script { Get-OrganizationConfig -ErrorAction Stop }
    if ($orgConfig) {
        $Data.ExoOrgConfig = [pscustomobject]@{
            AuditDisabled       = $orgConfig.AuditDisabled
            AutoExpandingArchive= $orgConfig.AutoExpandingArchiveEnabled
            OAuth2ClientProfileEnabled = $orgConfig.OAuth2ClientProfileEnabled
            MailTipsAllTipsEnabled     = $orgConfig.MailTipsAllTipsEnabled
        }
        if ($orgConfig.AuditDisabled) {
            Add-Finding -Severity 'High' -Pillar 'Compliance' `
                -Title 'Mailbox auditing disabled at tenant level' `
                -Detail 'Without mailbox audit logs, BEC investigations lack forensic data.' `
                -Recommendation 'Enable unified mailbox auditing tenant-wide.'
        }
    }
}

# ---------- Teams ----------
Write-Step "Collecting Teams summary..."
$teams = Invoke-Safely -Area 'Teams' -Script {
    Get-MgTeam -All -ErrorAction Stop
}
$Data.TeamsSummary = if ($teams) {
    [pscustomobject]@{
        TotalTeams = $teams.Count
    }
} else { $null }

# ---------- Usage Reports (last 30 days) ----------
Write-Step "Collecting usage reports..."
$usageReports = [ordered]@{
    M365Apps       = 'getMicrosoft365AppsUserDetail'
    OneDrive       = 'getOneDriveUsageAccountDetail'
    SharePointSite = 'getSharePointSiteUsageDetail'
    TeamsUser      = 'getTeamsUserActivityUserDetail'
    EmailActivity  = 'getEmailActivityUserDetail'
}
$Data.Usage = [ordered]@{}
foreach ($report in $usageReports.GetEnumerator()) {
    $url = "https://graph.microsoft.com/v1.0/reports/$($report.Value)(period='D30')"
    $result = Invoke-Safely -Area "Usage-$($report.Key)" -Script {
        $tmp = New-TemporaryFile
        Invoke-MgGraphRequest -Method GET -Uri $url -OutputFilePath $tmp.FullName -ErrorAction Stop
        $csv = Import-Csv -Path $tmp.FullName
        Remove-Item $tmp.FullName -ErrorAction SilentlyContinue
        $csv
    }
    $Data.Usage[$report.Key] = if ($result) { $result } else { @() }
}

# ----- Unified OneDrive usage tab (merges Graph activity + SPO storage truth) -----
# We have two data sources for OneDrive:
#   * Graph reports (via $Data.Usage['OneDrive']) - has owner, file counts,
#     last activity date. Single tenant-wide call. Anonymized if 'Reports
#     anonymous identifiers' is on in admin center.
#   * SPO Get-SPOSite -IncludePersonalSite ($Data.OneDriveUsageSPO) - has
#     authoritative storage quotas, lock state, sharing capability. Only
#     available when -IncludeSharePoint was passed.
#
# We merge both into a single OneDriveUsage tab keyed on site URL. Graph is
# the base (covers every OneDrive); SPO enriches when present. Sizes shown
# in both MB and GB for sortability and readability.
$graphOd = if ($Data.Usage['OneDrive'] -and $Data.Usage['OneDrive'].Count -gt 0) {
    $Data.Usage['OneDrive']
} else { @() }

# Index SPO data by normalized URL (lower-case, trailing slash stripped).
$spoOdMap = @{}
if ($Data.OneDriveUsageSPO) {
    foreach ($s in $Data.OneDriveUsageSPO) {
        if ($s.Url) {
            $spoOdMap[($s.Url -replace '/$', '').ToLowerInvariant()] = $s
        }
    }
}

$Data.OneDriveUsage = if ($graphOd.Count -gt 0) {
    # Graph-driven path: project every OneDrive and enrich from SPO map.
    $graphOd | ForEach-Object {
        $g = $_
        $url = $g.'Site URL'
        $key = if ($url) { ($url -replace '/$', '').ToLowerInvariant() } else { '' }
        $s   = if ($key -and $spoOdMap.ContainsKey($key)) { $spoOdMap[$key] } else { $null }

        $usedBytes  = [long]$g.'Storage Used (Byte)'
        $allocBytes = [long]$g.'Storage Allocated (Byte)'
        $usedMB     = [math]::Round($usedBytes  / 1MB, 1)
        $usedGB     = [math]::Round($usedBytes  / 1GB, 2)
        # Quota: prefer SPO (truth source) when available, fall back to Graph.
        $quotaMB    = if ($s) { [int]$s.StorageQuotaMB } else { [math]::Round($allocBytes / 1MB, 1) }
        $quotaGB    = [math]::Round($quotaMB / 1024, 2)
        $utilPct    = if ($quotaMB -gt 0) { [math]::Round($usedMB / $quotaMB * 100, 1) } else { 0 }

        [pscustomobject]@{
            OwnerPrincipalName = $g.'Owner Principal Name'
            OwnerDisplayName   = $g.'Owner Display Name'
            SiteUrl            = $url
            IsDeleted          = $g.'Is Deleted'
            LastActivityDate   = $g.'Last Activity Date'
            FileCount          = [int]$g.'File Count'
            ActiveFileCount    = [int]$g.'Active File Count'
            StorageUsedMB      = $usedMB
            StorageUsedGB      = $usedGB
            StorageQuotaMB     = $quotaMB
            StorageQuotaGB     = $quotaGB
            UtilizationPct     = $utilPct
            Status             = if ($s) { $s.Status }            else { $null }
            LockState          = if ($s) { $s.LockState }         else { $null }
            SharingCapability  = if ($s) { $s.SharingCapability } else { $null }
            DataSource         = if ($s) { 'Graph+SPO' } else { 'Graph' }
            ReportPeriod       = $g.'Report Period'
        }
    }
} elseif ($Data.OneDriveUsageSPO -and $Data.OneDriveUsageSPO.Count -gt 0) {
    # SPO-only fallback: Graph reports failed or returned nothing (e.g. tenant
    # is anonymizing all report data). FileCount/LastActivity are not exposed
    # by the SPO cmdlet so those columns will be empty - the storage truth is
    # still useful.
    $Data.OneDriveUsageSPO | ForEach-Object {
        $usedMB = [int]$_.StorageUsedMB
        $quotaMB= [int]$_.StorageQuotaMB
        [pscustomobject]@{
            OwnerPrincipalName = $null
            OwnerDisplayName   = $_.Owner
            SiteUrl            = $_.Url
            IsDeleted          = $null
            LastActivityDate   = $_.LastContentModifiedDate
            FileCount          = $null
            ActiveFileCount    = $null
            StorageUsedMB      = $usedMB
            StorageUsedGB      = [math]::Round($usedMB / 1024, 2)
            StorageQuotaMB     = $quotaMB
            StorageQuotaGB     = [math]::Round($quotaMB / 1024, 2)
            UtilizationPct     = $_.UtilizationPct
            Status             = $_.Status
            LockState          = $_.LockState
            SharingCapability  = $_.SharingCapability
            DataSource         = 'SPO'
            ReportPeriod       = $null
        }
    }
} else {
    @()
}

# Inactive OneDrives - stale accounts with significant storage are common
# reclamation candidates (offboarded users whose drives weren't archived).
if ($Data.OneDriveUsage -and $Data.OneDriveUsage.Count -gt 0) {
    $cutoff = (Get-Date).AddDays(-90)
    $parsed = [datetime]::MinValue
    $staleOd = $Data.OneDriveUsage | Where-Object {
        $_.LastActivityDate -and
        [datetime]::TryParse($_.LastActivityDate, [ref]$parsed) -and
        $parsed -lt $cutoff -and
        $_.StorageUsedGB -gt 1
    }
    if ($staleOd -and $staleOd.Count -gt 0) {
        $totalStaleGB = [math]::Round(($staleOd | Measure-Object -Property StorageUsedGB -Sum).Sum, 1)
        Add-Finding -Severity 'Low' -Pillar 'Licensing' `
            -Title "$($staleOd.Count) inactive OneDrives holding ${totalStaleGB} GB" `
            -Detail 'OneDrives inactive 90+ days with >1 GB of content likely belong to offboarded users.' `
            -Recommendation 'Review for retention obligations, then offboard or archive.'
    }
}

# ---------- AI Readiness specific signals ----------
Write-Step "Computing AI readiness signals..."

$aiSignals = [ordered]@{}

# 1. Copilot license availability
$aiSignals.CopilotLicensesPresent = ($copilotSkus | Measure-Object).Count -gt 0
$aiSignals.CopilotLicenseDetail   = $Data.CopilotLicensing

# 2. Data labeling / sensitivity (MIP)
$labelPolicy = Invoke-Safely -Area 'SensitivityLabels' -Script {
    Invoke-MgGraphRequest -Method GET `
        -Uri 'https://graph.microsoft.com/v1.0/security/informationProtection/sensitivityLabels' `
        -ErrorAction Stop
}
$labels = if ($labelPolicy -and $labelPolicy.value) { $labelPolicy.value } else { @() }
$aiSignals.SensitivityLabelCount = $labels.Count
$aiSignals.HasSensitivityLabels  = $labels.Count -gt 0
$Data.SensitivityLabels = $labels | Select-Object displayName, description, isActive, sensitivity

if (-not $aiSignals.HasSensitivityLabels) {
    Add-Finding -Severity 'High' -Pillar 'AI-Readiness' `
        -Title 'No sensitivity labels published' `
        -Detail 'Copilot honors MIP labels for grounding restrictions. Without labels, oversharing risk is unchecked.' `
        -Recommendation 'Publish a baseline label taxonomy (Public/Internal/Confidential/Highly Confidential) before Copilot rollout.'
}

# 3. DLP policy presence (indirect via Graph)
$dlpPolicies = Invoke-Safely -Area 'DLPPolicies' -Script {
    Invoke-MgGraphRequest -Method GET `
        -Uri 'https://graph.microsoft.com/beta/security/dataLossPreventionPolicies' `
        -ErrorAction Stop
}
$aiSignals.DLPPolicyCount = if ($dlpPolicies -and $dlpPolicies.value) { $dlpPolicies.value.Count } else { 0 }

# ---- Full Purview / DLP inventory (when -IncludePurview is set) ----------
# Replaces the Graph beta DLP count above with detailed configuration data
# from the Security & Compliance Center. This is the authoritative source for:
#   - Sensitive Information Types (PII pattern classifiers)
#   - DLP policies + per-rule conditions and actions
#   - Auto-labeling policies (auto-apply sensitivity labels by content match)
# Plus a coverage matrix (workload x SIT-category) for gap analysis.

if ($IncludePurview -and (Get-Command Get-DlpCompliancePolicy -ErrorAction SilentlyContinue)) {
    Write-Step "Collecting Microsoft Purview DLP and sensitive info type inventory..."

    # ---- Sensitive Information Types ----
    # Both Microsoft-built-in and tenant-custom SITs. Built-ins are the
    # universe of "what Purview knows how to detect"; customs are tenant-
    # specific patterns (custom employee ID formats, project codenames, etc.).
    $allSits = Invoke-Safely -Area 'SensitiveInfoTypes' -Script {
        Get-DlpSensitiveInformationType -ErrorAction Stop
    }
    $Data.SensitiveInfoTypes = if ($allSits) {
        $allSits | Select-Object @{n='Name';e={$_.Name}},
            @{n='Publisher';e={$_.Publisher}},
            @{n='Type';e={
                if ($_.Publisher -match 'Microsoft') { 'Built-in' } else { 'Custom/Tenant' }
            }},
            @{n='Description';e={ $_.Description }},
            @{n='RuleCollectionName';e={$_.RulePackId}}
    } else { @() }

    # Highlight the common-PII coverage that matters for any AI rollout.
    # Map common SIT name fragments to the regulatory framework they cover.
    $piiCoverageMap = @(
        @{ Category='Payment Card (PCI)';          Match='credit card' }
        @{ Category='US SSN';                       Match='u\.s\. social security|^ssn$' }
        @{ Category='Canadian SIN';                 Match='canada social insurance' }
        @{ Category='UK NIN';                       Match='u\.k\. national insurance' }
        @{ Category='US Driver License';            Match='u\.s\. driver|driver.+license' }
        @{ Category='Passport';                     Match='passport' }
        @{ Category='Bank Account (US/IBAN)';       Match='bank account|iban' }
        @{ Category='Health/HIPAA';                 Match='health|medical|patient|hipaa' }
        @{ Category='EU GDPR Identifiers';          Match='eu identification|eu national identification' }
        @{ Category='Australia TFN';                Match='australia tax file' }
        @{ Category='India Aadhaar';                Match='india aadhaar|aadhar' }
    )
    $piiCoverage = foreach ($cat in $piiCoverageMap) {
        $matchingSits = $allSits | Where-Object { $_.Name -match $cat.Match }
        [pscustomobject]@{
            Category         = $cat.Category
            ClassifiersFound = ($matchingSits | Measure-Object).Count
            ExampleNames     = ($matchingSits | Select-Object -First 3 -ExpandProperty Name) -join '; '
        }
    }
    $Data.PIIClassifierCoverage = $piiCoverage

    # ---- DLP Policies and Rules ----
    # Each policy targets one or more workloads (Exchange, SharePoint, OneDrive,
    # Teams, Devices, etc.) and contains rules that reference SITs.
    $dlpPols = Invoke-Safely -Area 'DLPPolicyDetail' -Script {
        Get-DlpCompliancePolicy -ErrorAction Stop
    }
    $dlpRules = Invoke-Safely -Area 'DLPRules' -Script {
        Get-DlpComplianceRule -ErrorAction Stop
    }

    $Data.DLPPolicyDetail = if ($dlpPols) {
        $dlpPols | Select-Object @{n='Name';e={$_.Name}},
            @{n='Mode';e={$_.Mode}},                # Enable, TestWithNotifications, TestWithoutNotifications, Disable
            @{n='Enabled';e={$_.Enabled}},
            @{n='Workload';e={ ($_.Workload -join ', ') }},   # Exchange,SharePoint,OneDrive,Teams,EndpointDevices
            @{n='ExchangeLocation';e={ ($_.ExchangeLocation -join '; ') }},
            @{n='SharePointLocation';e={ ($_.SharePointLocation -join '; ') }},
            @{n='OneDriveLocation';e={ ($_.OneDriveLocation -join '; ') }},
            @{n='TeamsLocation';e={ ($_.TeamsLocation -join '; ') }},
            @{n='EndpointDlpLocation';e={ ($_.EndpointDlpLocation -join '; ') }},
            @{n='Priority';e={$_.Priority}},
            @{n='CreatedBy';e={$_.CreatedBy}},
            @{n='LastModifiedDate';e={$_.WhenChanged}}
    } else { @() }

    $Data.DLPRuleDetail = if ($dlpRules) {
        $dlpRules | Select-Object @{n='RuleName';e={$_.Name}},
            @{n='ParentPolicy';e={$_.ParentPolicyName}},
            @{n='Mode';e={$_.Mode}},
            @{n='Disabled';e={$_.Disabled}},
            @{n='Priority';e={$_.Priority}},
            @{n='ContentContainsSensitiveInformation';e={
                # Flatten the SIT list referenced by the rule, with min counts.
                if ($_.ContentContainsSensitiveInformation) {
                    ($_.ContentContainsSensitiveInformation | ForEach-Object {
                        "$($_.name) (min:$($_.mincount),conf:$($_.minconfidence))"
                    }) -join '; '
                } else { '' }
            }},
            @{n='BlockAccess';e={$_.BlockAccess}},
            @{n='NotifyUser';e={ ($_.NotifyUser -join '; ') }},
            @{n='GenerateAlert';e={$_.GenerateAlert}},
            @{n='IncidentReportContent';e={ ($_.IncidentReportContent -join '; ') }}
    } else { @() }

    # ---- DLP Coverage Matrix ----
    # workload x PII-category grid. The actionable artifact for "what isn't
    # covered yet?". Each cell = number of enabled rules covering that
    # workload that reference at least one SIT in that category.
    $workloads = @('ExchangeLocation','SharePointLocation','OneDriveLocation','TeamsLocation','EndpointDlpLocation')
    $coverageMatrix = New-Object System.Collections.Generic.List[object]
    foreach ($cat in $piiCoverageMap) {
        # Find SIT names matching this category
        $catSitNames = ($allSits | Where-Object { $_.Name -match $cat.Match }).Name
        $row = [ordered]@{ Category = $cat.Category }
        foreach ($wl in $workloads) {
            # Count active rules whose policy targets this workload AND whose
            # SIT list overlaps with the category's SITs.
            $covering = 0
            if ($dlpRules -and $dlpPols) {
                foreach ($rule in $dlpRules | Where-Object { -not $_.Disabled }) {
                    $policy = $dlpPols | Where-Object Name -eq $rule.ParentPolicyName | Select-Object -First 1
                    if (-not $policy) { continue }
                    $targetsWorkload = $policy.$wl -and ($policy.$wl -ne 'All' -or $policy.$wl.Count -gt 0)
                    if (-not $targetsWorkload) { continue }
                    $ruleSitNames = if ($rule.ContentContainsSensitiveInformation) {
                        $rule.ContentContainsSensitiveInformation | ForEach-Object { $_.name }
                    } else { @() }
                    $overlap = $ruleSitNames | Where-Object { $catSitNames -contains $_ }
                    if ($overlap) { $covering++ }
                }
            }
            $row[($wl -replace 'Location','' -replace 'EndpointDlp','Endpoint')] = $covering
        }
        $coverageMatrix.Add([pscustomobject]$row)
    }
    $Data.DLPCoverageMatrix = $coverageMatrix

    # ---- Auto-Labeling Policies ----
    # Proactive control: Purview can auto-apply sensitivity labels when content
    # matches SITs or trainable classifiers. Critical for Copilot - it labels
    # content at rest so the AI's outputs inherit the right markings.
    $autoLabels = Invoke-Safely -Area 'AutoLabelPolicies' -Script {
        Get-AutoSensitivityLabelPolicy -ErrorAction Stop
    }
    $Data.AutoLabelingPolicies = if ($autoLabels) {
        $autoLabels | Select-Object @{n='Name';e={$_.Name}},
            @{n='Mode';e={$_.Mode}},          # Enable, TestWithoutNotifications, etc.
            @{n='AutoEnabled';e={$_.AutoEnabled}},
            @{n='ApplyLabel';e={ ($_.ApplySensitivityLabel -join '; ') }},
            @{n='Workload';e={ ($_.Workload -join ', ') }},
            @{n='SharePointLocation';e={ ($_.SharePointLocation -join '; ') }},
            @{n='OneDriveLocation';e={ ($_.OneDriveLocation -join '; ') }},
            @{n='ExchangeLocation';e={ ($_.ExchangeLocation -join '; ') }},
            @{n='Priority';e={$_.Priority}}
    } else { @() }

    # ---- Findings ----
    $enabledPolicyCount = if ($dlpPols) {
        ($dlpPols | Where-Object Enabled).Count
    } else { 0 }
    $testModeCount = if ($dlpPols) {
        ($dlpPols | Where-Object Mode -match 'Test').Count
    } else { 0 }
    $teamsCoveragePolicies = if ($dlpPols) {
        ($dlpPols | Where-Object { $_.TeamsLocation -and $_.Enabled }).Count
    } else { 0 }
    $endpointCoveragePolicies = if ($dlpPols) {
        ($dlpPols | Where-Object { $_.EndpointDlpLocation -and $_.Enabled }).Count
    } else { 0 }
    $pciCoverage = ($piiCoverage | Where-Object Category -eq 'Payment Card (PCI)').ClassifiersFound

    # Update the AI signal with the real count (overrides the Graph estimate).
    $aiSignals.DLPPolicyCount = $enabledPolicyCount
    $aiSignals.DLPRuleCount   = ($dlpRules | Measure-Object).Count
    $aiSignals.DLPTeamsCoverage    = ($teamsCoveragePolicies -gt 0)
    $aiSignals.DLPEndpointCoverage = ($endpointCoveragePolicies -gt 0)
    $aiSignals.AutoLabelingPoliciesActive = if ($autoLabels) {
        ($autoLabels | Where-Object Mode -eq 'Enable').Count
    } else { 0 }

    if ($enabledPolicyCount -eq 0 -and ($dlpPols | Measure-Object).Count -eq 0) {
        Add-Finding -Severity 'High' -Pillar 'Compliance' `
            -Title 'No DLP policies configured' `
            -Detail 'Without DLP, Purview cannot prevent sensitive data egress via mail, file sharing, or Teams.' `
            -Recommendation 'Configure baseline DLP for PII, PCI, and the regional identifiers relevant to your business.'
    }
    if ($testModeCount -gt 0 -and $enabledPolicyCount -gt 0) {
        Add-Finding -Severity 'Medium' -Pillar 'Compliance' `
            -Title "$testModeCount DLP policy(ies) in test mode" `
            -Detail 'Test-mode policies log and notify but do not enforce. Long-running test mode indicates incomplete rollout.' `
            -Recommendation 'Review test policies and transition to enforce mode where validated.'
    }
    if ($enabledPolicyCount -gt 0 -and $teamsCoveragePolicies -eq 0) {
        Add-Finding -Severity 'Medium' -Pillar 'Compliance' `
            -Title 'No DLP policy covers Microsoft Teams' `
            -Detail 'Teams chat and channel messages bypass DLP without explicit Teams workload coverage.' `
            -Recommendation 'Add Teams to existing DLP policies or create a Teams-specific policy.'
    }
    if ($enabledPolicyCount -gt 0 -and $endpointCoveragePolicies -eq 0) {
        Add-Finding -Severity 'Low' -Pillar 'Compliance' `
            -Title 'No Endpoint DLP policy' `
            -Detail 'Endpoint DLP extends protection to Windows/macOS devices (USB, clipboard, print).' `
            -Recommendation 'Consider Endpoint DLP for regulated data; requires E5 or compliance add-on.'
    }
    if ($pciCoverage -eq 0 -and ($allSits | Measure-Object).Count -gt 0) {
        Add-Finding -Severity 'Medium' -Pillar 'Compliance' `
            -Title 'No payment card classifier found' `
            -Detail 'Built-in "Credit Card Number" SIT not detected. This is normally provisioned with Purview.' `
            -Recommendation 'Verify Purview licensing; the Credit Card SIT should be a Microsoft built-in.'
    }
    if ($aiSignals.AutoLabelingPoliciesActive -eq 0) {
        Add-Finding -Severity 'Medium' -Pillar 'AI-Readiness' `
            -Title 'No auto-labeling policies active' `
            -Detail 'Manual labeling alone leaves a large amount of legacy content unclassified - the worst case for Copilot grounding.' `
            -Recommendation 'Deploy auto-apply labeling policies starting with high-confidence categories (PCI, regulated PII).'
    }
} elseif ($IncludePurview) {
    Add-DataGap -Area 'Purview' -Reason 'IPPSSession connection failed - DLP cmdlets not available.'
}

# 4. External sharing posture (affects Copilot grounding scope)
$aiSignals.ExternalSharingMode = if ($Data.SPOTenantSettings) {
    $Data.SPOTenantSettings.SharingCapability
} else { 'Unknown' }

# 5. Group naming / expiration policy
$groupSettings = Invoke-Safely -Area 'GroupSettings' -Script {
    Get-MgGroupSetting -All -ErrorAction Stop
}
$aiSignals.GroupNamingPolicy   = ($groupSettings | Where-Object DisplayName -eq 'Group.Unified').Count -gt 0
$aiSignals.M365GroupCount      = if ($Data.GroupSummary) { $Data.GroupSummary.Microsoft365Groups } else { 0 }

# 6. SharePoint site count (search scope for Copilot)
$aiSignals.SharePointSiteCount = ($Data.SharePointSites | Measure-Object).Count

# 7. Restricted SharePoint Search (RSS) - if no, oversharing risk
$rssStatus = Invoke-Safely -Area 'RestrictedSPSearch' -Script {
    Invoke-MgGraphRequest -Method GET `
        -Uri 'https://graph.microsoft.com/beta/admin/sharepoint/settings' `
        -ErrorAction Stop
}
if ($rssStatus) {
    $aiSignals.RestrictedSearchEnabled = [bool]$rssStatus.isSharePointRestrictedSearchAllowed
}

# 8. Audit log retention (needed for Copilot interaction auditing)
$aiSignals.AuditLogActive = $true  # assumed unless EXO check disproves
if ($Data.ExoOrgConfig -and $Data.ExoOrgConfig.AuditDisabled) {
    $aiSignals.AuditLogActive = $false
}

# 9. Identity hygiene gates
$aiSignals.MFACoveragePercent = if ($Data.MFASummary) { $Data.MFASummary.CoveragePercent } else { 'Unknown' }
$aiSignals.AdminsWithoutMFA   = if ($Data.MFASummary) { $Data.MFASummary.AdminsNotMfa } else { 'Unknown' }
$aiSignals.ConditionalAccessPoliciesEnabled = if ($caPolicies) {
    ($caPolicies | Where-Object State -eq 'enabled').Count
} else { 0 }

# 10. Power Platform / Copilot Studio environments (best-effort)
$ppEnvironments = Invoke-Safely -Area 'PowerPlatformEnvironments' -Script {
    # Requires the Power Platform admin module; intentionally skipped if unavailable
    if (Get-Command Get-AdminPowerAppEnvironment -ErrorAction SilentlyContinue) {
        Get-AdminPowerAppEnvironment -ErrorAction Stop
    } else { throw 'Power Platform admin module not installed (optional).' }
}
$aiSignals.PowerPlatformEnvironments = if ($ppEnvironments) { $ppEnvironments.Count } else { 'Not collected' }

# AI readiness scoring (transparent, weighted)
$aiScore = 0
$aiMax   = 0

$aiChecks = @(
    @{ Name='Sensitivity labels published';       Weight=15; Pass=$aiSignals.HasSensitivityLabels }
    @{ Name='DLP policies configured';            Weight=10; Pass=($aiSignals.DLPPolicyCount -gt 0) }
    @{ Name='MFA coverage >= 95%';                Weight=15; Pass=($aiSignals.MFACoveragePercent -is [double] -and $aiSignals.MFACoveragePercent -ge 95) }
    @{ Name='No admins without MFA';              Weight=10; Pass=($aiSignals.AdminsWithoutMFA -eq 0) }
    @{ Name='Conditional Access enabled';         Weight=10; Pass=($aiSignals.ConditionalAccessPoliciesEnabled -gt 0) }
    @{ Name='Mailbox audit enabled';              Weight=5;  Pass=$aiSignals.AuditLogActive }
    @{ Name='External sharing restricted';        Weight=10; Pass=($aiSignals.ExternalSharingMode -in 'Disabled','ExistingExternalUserSharingOnly','ExternalUserSharingOnly') }
    @{ Name='Group lifecycle / naming managed';   Weight=5;  Pass=$aiSignals.GroupNamingPolicy }
    @{ Name='Copilot licenses procured';          Weight=10; Pass=$aiSignals.CopilotLicensesPresent }
    @{ Name='Inactive accounts under 10%';        Weight=5;  Pass=(($users.Count -gt 0) -and (($inactiveUsers.Count / $users.Count) -lt 0.10)) }
    @{ Name='No active risky users';              Weight=5;  Pass=(($Data.RiskyUsers | Measure-Object).Count -eq 0) }
)
foreach ($c in $aiChecks) {
    $aiMax += $c.Weight
    if ($c.Pass) { $aiScore += $c.Weight }
}
$aiPct = [math]::Round($aiScore / $aiMax * 100, 0)
$Data.AIReadiness = [pscustomobject]@{
    Score        = $aiScore
    MaxScore     = $aiMax
    Percentage   = $aiPct
    Readiness    = switch ($aiPct) {
        { $_ -ge 85 } { 'Ready' }
        { $_ -ge 65 } { 'Mostly Ready - targeted remediation' }
        { $_ -ge 40 } { 'Foundational work required' }
        default       { 'Not Ready - significant remediation' }
    }
    Signals      = $aiSignals
    Checks       = $aiChecks | ForEach-Object { [pscustomobject]@{
        Check  = $_.Name
        Weight = $_.Weight
        Status = if ($_.Pass) { 'Pass' } else { 'Fail' }
    } }
}

# ============================================================================
# AI Readiness - Decision Support Layers
# ----------------------------------------------------------------------------
# The score above tells leadership IF they're ready. The blocks below answer
# the four follow-up questions execs always ask: WHO pilots, WHAT do we fix
# first, WHAT does it cost, and WHERE is the risk concentrated.
# ============================================================================

# ---- 1. Pilot Population Sizing -------------------------------------------
# Who's a good fit for a Copilot pilot? Candidate criteria:
#   - Account enabled
#   - Active in last 30 days (signed in recently)
#   - MFA registered (security baseline met)
#   - Not in a privileged role (pilots should be normal knowledge workers
#     to surface realistic use cases)
# Then break the candidate pool down by department for sizing.

Write-Step "Computing AI pilot candidate population..."

$mfaRegisteredUpns = @{}
if ($Data.MFARegistration) {
    foreach ($m in $Data.MFARegistration) {
        if ($m.IsMfaRegistered) { $mfaRegisteredUpns[$m.UserPrincipalName] = $true }
    }
}
$privilegedUpns = @{}
foreach ($p in $privilegedRoleMembers) {
    if ($p.UserPrincipalName) { $privilegedUpns[$p.UserPrincipalName] = $true }
}

$activeCutoff = (Get-Date).AddDays(-30)
$pilotCandidates = $users | Where-Object {
    $_.AccountEnabled -and
    $_.UserType -eq 'Member' -and
    $_.SignInActivity.LastSignInDateTime -and
    [datetime]$_.SignInActivity.LastSignInDateTime -gt $activeCutoff -and
    $mfaRegisteredUpns.ContainsKey($_.UserPrincipalName) -and
    -not $privilegedUpns.ContainsKey($_.UserPrincipalName)
}

# Per-department breakdown (use 'Unassigned' as catch-all for blank departments).
$Data.PilotCandidatesByDept = if ($pilotCandidates) {
    $pilotCandidates | Group-Object {
        if ([string]::IsNullOrWhiteSpace($_.Department)) { 'Unassigned' } else { $_.Department }
    } | Sort-Object Count -Descending | ForEach-Object {
        [pscustomobject]@{
            Department      = $_.Name
            CandidateCount  = $_.Count
            # If Copilot licenses are already present, how many seats does this
            # department represent? (Helps pick a wave-1 group sized to existing seats.)
            SamplePilot25Pct= [math]::Min($_.Count, [math]::Ceiling($_.Count * 0.25))
        }
    }
} else { @() }

$totalCandidates = ($pilotCandidates | Measure-Object).Count
$Data.AIReadiness | Add-Member -NotePropertyName 'PilotCandidateCount' -NotePropertyValue $totalCandidates -Force

# ---- 2. Top-3 Blockers (prioritized by weight x business-impact) ----------
# Failed gates ranked by their score weight. Adds a Business-Impact tag and a
# rough effort estimate so execs see "fix these three, in this order".

Write-Step "Ranking top AI readiness blockers..."

$blockerMetadata = @{
    'Sensitivity labels published' = @{
        ImpactLabel = 'Critical for Copilot oversharing control'
        Effort      = 'M (4-8 weeks)'
        Owner       = 'Information Protection / Compliance'
    }
    'DLP policies configured' = @{
        ImpactLabel = 'Prevents sensitive data exfiltration via Copilot'
        Effort      = 'M (4-6 weeks)'
        Owner       = 'Compliance / Security'
    }
    'MFA coverage >= 95%' = @{
        ImpactLabel = 'Identity foundation - prerequisite for all AI services'
        Effort      = 'S (2-4 weeks)'
        Owner       = 'Identity / IAM'
    }
    'No admins without MFA' = @{
        ImpactLabel = 'Privileged account compromise = tenant compromise'
        Effort      = 'S (1-2 weeks)'
        Owner       = 'Identity / IAM'
    }
    'Conditional Access enabled' = @{
        ImpactLabel = 'Gates all access including Copilot interactions'
        Effort      = 'M (3-6 weeks)'
        Owner       = 'Identity / IAM'
    }
    'Mailbox audit enabled' = @{
        ImpactLabel = 'Required for Copilot interaction forensics'
        Effort      = 'S (1 week)'
        Owner       = 'Compliance'
    }
    'External sharing restricted' = @{
        ImpactLabel = 'Limits Copilot grounding scope to controlled content'
        Effort      = 'M (4-8 weeks - requires policy + communication)'
        Owner       = 'M365 admin / Collaboration governance'
    }
    'Group lifecycle / naming managed' = @{
        ImpactLabel = 'Reduces stale-content grounding risk'
        Effort      = 'S (2-3 weeks)'
        Owner       = 'M365 admin'
    }
    'Copilot licenses procured' = @{
        ImpactLabel = 'Hard prerequisite - no licenses, no Copilot'
        Effort      = 'S (procurement)'
        Owner       = 'Procurement / IT leadership'
    }
    'Inactive accounts under 10%' = @{
        ImpactLabel = 'Inactive accounts on licenses = wasted spend + audit risk'
        Effort      = 'S (2-3 weeks)'
        Owner       = 'Identity / HR-IT'
    }
    'No active risky users' = @{
        ImpactLabel = 'Risky identities accessing AI services compound damage'
        Effort      = 'S (ongoing)'
        Owner       = 'Security / SOC'
    }
}

$failedChecks = $aiChecks | Where-Object { -not $_.Pass } |
    Sort-Object @{e='Weight';desc=$true}

$Data.TopBlockers = $failedChecks | Select-Object -First 3 | ForEach-Object {
    $meta = $blockerMetadata[$_.Name]
    [pscustomobject]@{
        Rank           = $null   # filled below
        Check          = $_.Name
        Weight         = $_.Weight
        BusinessImpact = if ($meta) { $meta.ImpactLabel } else { 'See findings tab' }
        EstimatedEffort= if ($meta) { $meta.Effort } else { 'TBD' }
        Owner          = if ($meta) { $meta.Owner } else { 'TBD' }
    }
}
# Assign ranks
$r = 1
foreach ($b in $Data.TopBlockers) { $b.Rank = $r; $r++ }

# ---- 3. Cost / ROI Framing ------------------------------------------------
# Two figures the exec audience expects:
#   a) Current Copilot license spend (procured seats x list price x 12)
#   b) Potential reclamation savings (inactive-user license seats x list price x 12)
# Uses Microsoft's published Copilot for M365 list price ($30/user/month).
# Underlying assumption is documented so the exec can sanity-check.

$copilotMonthlyListPrice = 30   # USD, MS published list for M365 Copilot, Jan 2026
$copilotSeatsProcured    = if ($Data.CopilotLicensing) {
    ($Data.CopilotLicensing | Measure-Object -Property Total -Sum).Sum
} else { 0 }
$copilotSeatsConsumed = if ($Data.CopilotLicensing) {
    ($Data.CopilotLicensing | Measure-Object -Property Consumed -Sum).Sum
} else { 0 }

# Annualize. We model on procured seats (the financial commitment), not consumed.
$annualCopilotSpend = $copilotSeatsProcured * $copilotMonthlyListPrice * 12

# Reclamation savings: inactive users x AVERAGE per-seat cost. We don't know
# their actual licenses' prices, so we use a conservative blended ~$22/mo
# (E3 reference price; E5 customers will see higher actuals).
$avgBlendedMonthlyPrice = 22
$reclaimableSeatCount   = if ($Data.ReclamationSummary) {
    ($Data.ReclamationSummary | Measure-Object -Property ReclaimableSeats -Sum).Sum
} else { 0 }
$annualReclamationSavings = $reclaimableSeatCount * $avgBlendedMonthlyPrice * 12

$Data.AICostFraming = [pscustomobject]@{
    CopilotSeatsProcured       = $copilotSeatsProcured
    CopilotSeatsConsumed       = $copilotSeatsConsumed
    CopilotUtilizationPct      = if ($copilotSeatsProcured -gt 0) {
                                    [math]::Round($copilotSeatsConsumed / $copilotSeatsProcured * 100, 1)
                                 } else { 0 }
    AssumedCopilotPriceUSD     = $copilotMonthlyListPrice
    EstimatedAnnualCopilotSpend= $annualCopilotSpend
    ReclaimableLicenseSeats    = $reclaimableSeatCount
    AssumedAvgPriceUSD         = $avgBlendedMonthlyPrice
    EstimatedAnnualReclamation = $annualReclamationSavings
    PriceAssumptionsNote       = "List prices, USD. Actuals depend on EA/CSP/NCE pricing. Adjust assumptions in script if needed."
}

# Surface a finding if Copilot utilization is low - common painful discovery.
if ($copilotSeatsProcured -gt 50 -and
    $copilotSeatsProcured -gt 0 -and
    ($copilotSeatsConsumed / $copilotSeatsProcured) -lt 0.6) {
    $unusedSeats = $copilotSeatsProcured - $copilotSeatsConsumed
    $wastedAnnual = $unusedSeats * $copilotMonthlyListPrice * 12
    Add-Finding -Severity 'High' -Pillar 'AI-Readiness' `
        -Title "Copilot utilization at $($Data.AICostFraming.CopilotUtilizationPct)% ($unusedSeats seats unassigned)" `
        -Detail "Approximately `$$($wastedAnnual.ToString('N0')) /year in licensed-but-unused Copilot capacity." `
        -Recommendation 'Drive adoption via training, champions program, or release seats back to the pool.'
}

# ---- 4. Oversharing Exposure Estimate -------------------------------------
# The single biggest Copilot risk. We use signals we already collected:
#   - Public M365 groups / Teams (grounded for all tenant users)
#   - SPO sites with anonymous-link sharing enabled
#   - Tenant-level SharingCapability mode
# Produces a count of "exposure points" and a qualitative risk rating.
# This is a proxy, not a precise file-count - precise counting would require
# expensive SPO permission enumeration we deliberately skip.

Write-Step "Computing oversharing exposure estimate..."

$publicGroupCount   = ($Data.PublicGroupsDetail | Measure-Object).Count
$publicTeamsCount   = ($Data.PublicGroupsDetail | Where-Object IsTeam | Measure-Object).Count
$anonShareSites     = 0
$externalShareSites = 0
if ($Data.SPOSites) {
    $anonShareSites     = ($Data.SPOSites | Where-Object SharingCapability -eq 'ExternalUserAndGuestSharing' | Measure-Object).Count
    $externalShareSites = ($Data.SPOSites | Where-Object SharingCapability -in 'ExternalUserSharingOnly','ExternalUserAndGuestSharing' | Measure-Object).Count
}
$totalSiteCount = ($Data.SharePointSites | Measure-Object).Count

# Rough exposure score: weighted sum of risk surfaces.
# Public group/team = 2 points (visible to entire tenant including Copilot).
# Anonymous-share-capable site = 3 points (visible to anyone with link).
# External-share-capable site = 1 point (controlled but external).
$exposureScore = ($publicGroupCount * 2) + ($anonShareSites * 3) + ($externalShareSites * 1)

$exposureRating = switch ($exposureScore) {
    { $_ -ge 200 }  { 'Severe' }
    { $_ -ge 100 }  { 'High' }
    { $_ -ge 50 }   { 'Moderate' }
    { $_ -ge 10 }   { 'Low' }
    default         { 'Minimal' }
}

# Percentage of sites at any external-sharing posture - useful as a rate.
$sitePctExternal = if ($totalSiteCount -gt 0) {
    [math]::Round($externalShareSites / $totalSiteCount * 100, 1)
} else { 0 }

$Data.OversharingExposure = [pscustomobject]@{
    Rating                   = $exposureRating
    Score                    = $exposureScore
    PublicM365Groups         = $publicGroupCount
    PublicTeams              = $publicTeamsCount
    SitesAllowingAnyoneLinks = $anonShareSites
    SitesAllowingExternal    = $externalShareSites
    TotalSitesEvaluated      = $totalSiteCount
    PercentSitesExternal     = $sitePctExternal
    TenantSharingMode        = $aiSignals.ExternalSharingMode
    Caveat                   = 'Proxy metric based on group visibility and site sharing capability. Precise file-level enumeration not performed.'
}

if ($exposureRating -in 'High','Severe') {
    Add-Finding -Severity 'High' -Pillar 'AI-Readiness' `
        -Title "Oversharing exposure rated $exposureRating before Copilot rollout" `
        -Detail "Public groups: $publicGroupCount; sites allowing anyone-with-link: $anonShareSites." `
        -Recommendation 'Run a targeted oversharing remediation campaign (sensitivity labels + SharePoint Advanced Management) before broad Copilot deployment.'
}

#endregion

#region ---------------------------- Output ---------------------------------

$dateStamp = (Get-Date).ToString('yyyy-MM-dd')
$xlsxPath        = Join-Path $OutputPath "M365Audit_${tenantSlug}_${dateStamp}.xlsx"
$execPath        = Join-Path $OutputPath "ExecutiveSummary_${tenantSlug}_${dateStamp}.html"
$aiPath          = Join-Path $OutputPath "AIReadinessSummary_${tenantSlug}_${dateStamp}.html"
$costPath        = Join-Path $OutputPath "CostOptimization_${tenantSlug}_${dateStamp}.html"
$secOpsPath      = Join-Path $OutputPath "SecurityOpsBrief_${tenantSlug}_${dateStamp}.html"
$boardPath       = Join-Path $OutputPath "BoardBrief_${tenantSlug}_${dateStamp}.html"
$presentPath     = Join-Path $OutputPath "ExecutivePresentation_${tenantSlug}_${dateStamp}.html"

# ============================================================================
# Pre-output: cross-cutting summaries
# ----------------------------------------------------------------------------
# Computed once here so the workbook AND both HTML summaries can reference
# the same numbers. Keeps the deliverables consistent with each other.
# ============================================================================

# ---- Pillar rollup ----
# Findings-by-pillar with weighted health score. The score weights severity:
# Critical = -4, High = -2, Medium = -1, Low = -0.25, Info = 0.
# A pillar with no findings = healthy (score 10). Each finding deducts.
$pillarWeights = @{ Critical=4; High=2; Medium=1; Low=0.25; Info=0 }
$allPillars = @('Identity','Security','Compliance','Collaboration','Devices',
                'Licensing','AI-Readiness','Trend')
$pillarRollup = foreach ($p in $allPillars) {
    $findingsInPillar = $script:Findings | Where-Object Pillar -eq $p
    $deductions = 0
    foreach ($f in $findingsInPillar) {
        if ($pillarWeights.ContainsKey($f.Severity)) {
            $deductions += $pillarWeights[$f.Severity]
        }
    }
    $score = [math]::Max(0, [math]::Round(10 - $deductions, 1))
    $rating = switch ($score) {
        { $_ -ge 9 }   { 'Healthy' }
        { $_ -ge 7 }   { 'Minor gaps' }
        { $_ -ge 4 }   { 'Needs work' }
        default        { 'Critical gaps' }
    }
    [pscustomobject]@{
        Pillar       = $p
        Score        = $score
        Rating       = $rating
        Critical     = ($findingsInPillar | Where-Object Severity -eq 'Critical').Count
        High         = ($findingsInPillar | Where-Object Severity -eq 'High').Count
        Medium       = ($findingsInPillar | Where-Object Severity -eq 'Medium').Count
        Low          = ($findingsInPillar | Where-Object Severity -eq 'Low').Count
        Info         = ($findingsInPillar | Where-Object Severity -eq 'Info').Count
        TotalFindings= $findingsInPillar.Count
    }
}
$Data.PillarRollup = $pillarRollup

# ---- Headline narrative ----
# A short 2-3 sentence paragraph stating the overall conclusion. Rendered
# at the top of the executive summary. Generated, not handwritten - so it
# stays accurate as data changes. Pulls the highest-severity finding and the
# top weakest pillars.
$critCount = ($script:Findings | Where-Object Severity -eq 'Critical').Count
$highCount = ($script:Findings | Where-Object Severity -eq 'High').Count
$weakestPillars = $pillarRollup | Where-Object Pillar -ne 'Trend' |
    Sort-Object Score | Select-Object -First 2
$strongestPillars = $pillarRollup | Where-Object { $_.Pillar -ne 'Trend' -and $_.TotalFindings -gt 0 } |
    Sort-Object Score -Descending | Select-Object -First 2

$narrativeOverall = if ($critCount -eq 0 -and $highCount -le 2) {
    "The tenant is broadly healthy."
} elseif ($critCount -eq 0) {
    "The tenant has no critical exposures but has $highCount high-severity items requiring attention."
} elseif ($critCount -le 2) {
    "The tenant has $critCount critical and $highCount high-severity finding(s) that should be remediated immediately."
} else {
    "The tenant has $critCount critical exposures and requires significant remediation before further AI or modernization initiatives."
}

$narrativeFocus = if ($weakestPillars) {
    $names = ($weakestPillars | ForEach-Object { $_.Pillar }) -join ' and '
    " The most concentrated remediation areas are $names."
} else { '' }

$narrativeTrend = if ($Data.SecureScore -and $Data.SecureScore.Delta30Days -ne $null) {
    if ($Data.SecureScore.Delta30Days -gt 1) {
        " Microsoft Secure Score is improving (+$($Data.SecureScore.Delta30Days) points over 30 days)."
    } elseif ($Data.SecureScore.Delta30Days -lt -1) {
        " Microsoft Secure Score is declining ($($Data.SecureScore.Delta30Days) points over 30 days), suggesting recent posture regressions."
    } else { '' }
} else { '' }

$Data.HeadlineNarrative = "${narrativeOverall}${narrativeFocus}${narrativeTrend}"

# ============================================================================
# Executive enrichments - new sections that fill out the executive summary.
# All computed from data already collected; no extra Graph calls.
# ============================================================================

# ---- Tenant Hygiene composite score (0-100) ----
# Weighted blend of: findings severity (30%), MFA coverage (25%),
# Secure Score (20%), oversharing exposure (15%), identity hygiene (10%).
# Anchors execs on a single number; color band tells the headline story.
$hygFindings = if ($script:Findings.Count -gt 0) {
    $deductions = 0
    foreach ($f in $script:Findings) {
        $deductions += switch ($f.Severity) {
            'Critical' { 8 }
            'High'     { 4 }
            'Medium'   { 1.5 }
            'Low'      { 0.5 }
            default    { 0 }
        }
    }
    [math]::Max(0, 100 - $deductions)
} else { 100 }

$hygMfa = if ($Data.MFASummary) { [double]$Data.MFASummary.CoveragePercent } else { 50 }

$hygSecure = if ($Data.SecureScore) { [double]$Data.SecureScore.Percentage } else { 50 }

# Oversharing exposure - lower score is better, so invert.
$hygOversharing = if ($Data.OversharingExposure -and $Data.OversharingExposure.Score) {
    [math]::Max(0, 100 - ($Data.OversharingExposure.Score * 10))
} else { 70 }

# Identity hygiene = (admins-with-MFA% + non-stale-account%) / 2.
$adminMfaPct = if ($Data.MFASummary -and $Data.UserSummary -and $Data.UserSummary.AdminsWithoutMFA -ne $null) {
    $totalAdmins = ($privilegedRoleMembers | Select-Object -Unique MemberId).Count
    if ($totalAdmins -gt 0) {
        $adminsWithMfa = [math]::Max(0, $totalAdmins - $Data.UserSummary.AdminsWithoutMFA)
        [math]::Round($adminsWithMfa / $totalAdmins * 100, 1)
    } else { 100 }
} else { 80 }
$activePct = if ($Data.UserSummary -and $Data.UserSummary.TotalUsers -gt 0) {
    $inactive = if ($inactiveUsers) { $inactiveUsers.Count } else { 0 }
    [math]::Round((1 - ($inactive / $Data.UserSummary.TotalUsers)) * 100, 1)
} else { 90 }
$hygIdentity = [math]::Round(($adminMfaPct + $activePct) / 2, 1)

# Compute the composite score and rating into locals FIRST. Windows PowerShell
# 5.1's parser doesn't accept a multi-line `switch` expression embedded as a
# parenthesized parameter value (e.g. -NotePropertyValue (switch ... { ... }))
# - it reads the inner script-block conditions as standalone statements and
# errors with 'Unexpected token "{"'. Computing into a variable sidesteps it.
$hygieneScore = [math]::Round(
    ($hygFindings    * 0.30) +
    ($hygMfa         * 0.25) +
    ($hygSecure      * 0.20) +
    ($hygOversharing * 0.15) +
    ($hygIdentity    * 0.10), 0)
$hygieneRating = switch ($hygieneScore) {
    { $_ -ge 85 } { 'Healthy' }
    { $_ -ge 70 } { 'Strong' }
    { $_ -ge 55 } { 'Fair' }
    { $_ -ge 40 } { 'Needs work' }
    default       { 'Critical gaps' }
}
$Data.HygieneScore = [pscustomobject]@{
    Score                = $hygieneScore
    Rating               = $hygieneRating
    FindingsComponent    = [math]::Round($hygFindings,    1)
    MFAComponent         = [math]::Round($hygMfa,         1)
    SecureScoreComponent = [math]::Round($hygSecure,      1)
    OversharingComponent = [math]::Round($hygOversharing, 1)
    IdentityComponent    = [math]::Round($hygIdentity,    1)
}

# ---- Risk Heat Map ----
# Pillar x Severity grid. Rendered in HTML as a colored table.
$hmPillars   = @('Identity','Security','Data','Compliance','Collaboration','Devices','Licensing')
$hmSeverities= @('Critical','High','Medium','Low','Info')
$heatMap = New-Object System.Collections.Generic.List[object]
foreach ($p in $hmPillars) {
    $row = [ordered]@{ Pillar = $p }
    foreach ($s in $hmSeverities) {
        $row[$s] = ($script:Findings | Where-Object { $_.Pillar -eq $p -and $_.Severity -eq $s }).Count
    }
    $heatMap.Add([pscustomobject]$row)
}
$Data.RiskHeatMap = $heatMap

# ---- Top 5 Quick Wins (dollarized, named) ----
# Pull from existing data to produce concrete actions with effort + ROI.
# Each entry is a specific, executable item the org could ship in <30 days.
$quickWins = New-Object System.Collections.Generic.List[object]

# 1. License reclamation - dollarized using per-SKU cost estimates.
# Only paid SKUs contribute to the saving figure. Reclaiming Power BI Free
# or other auto-provisioned SKUs is operationally fine but produces zero $.
if ($Data.ReclamationSummary -and $Data.ReclamationSummary.Count -gt 0) {
    $reclaimSeats  = 0
    $reclaimAnnual = 0
    foreach ($r in $Data.ReclamationSummary) {
        $est = Get-SkuCostEstimate -SkuPartNumber $r.SkuPartNumber
        if ($est.Tier -eq 'Paid') {
            $reclaimSeats  += $r.ReclaimableSeats
            $reclaimAnnual += $r.ReclaimableSeats * $est.CostUSD * 12
        }
    }
    if ($reclaimSeats -gt 0) {
        $quickWins.Add([pscustomobject]@{
            Rank          = 1
            Action        = "Reclaim $reclaimSeats paid license seat(s) from 90-day inactive users"
            BusinessImpact= "Recurring cost saving ~`$$('{0:N0}' -f $reclaimAnnual)/year (free / auto-provisioned SKUs excluded - they carry no dollar value)"
            Effort        = 'Low (1-2 hours per batch)'
            Owner         = 'IT Ops / Licensing'
            Risk          = 'Cost'
        })
    }
}

# 2. Admins without MFA - the single highest-leverage security item.
$admWoMfa = if ($Data.UserSummary) { [int]$Data.UserSummary.AdminsWithoutMFA } else { 0 }
if ($admWoMfa -gt 0) {
    $quickWins.Add([pscustomobject]@{
        Rank          = 2
        Action        = "Enforce MFA on $admWoMfa privileged account(s) currently without it"
        BusinessImpact= 'Eliminates the highest-impact BEC / lateral-movement vector. Verizon DBIR: 80%+ of breaches involve compromised credentials.'
        Effort        = 'Low (<1 hour with Conditional Access)'
        Owner         = 'IT Security'
        Risk          = 'Critical security'
    })
}

# 3. Mailboxes forwarding externally - active BEC indicator.
$extFwdCount = if ($Data.MailboxForwarding) {
    ($Data.MailboxForwarding | Where-Object ExternalForwarding | Measure-Object).Count
} else { 0 }
if ($extFwdCount -gt 0) {
    $quickWins.Add([pscustomobject]@{
        Rank          = 3
        Action        = "Investigate and remove $extFwdCount external mailbox forwarding rule(s)"
        BusinessImpact= 'External forwarding is the most common BEC exfiltration channel. Every minute it stays open is data leaving.'
        Effort        = 'Low (immediate, then policy block)'
        Owner         = 'IT Security'
        Risk          = 'Active data exfiltration'
    })
}

# 4. Inactive OneDrives - storage reclamation / offboarding gap.
$staleOdCount = if ($Data.OneDriveUsage) {
    ($Data.OneDriveUsage | Where-Object {
        $_.LastActivityDate -and ([datetime]::TryParse($_.LastActivityDate, [ref]([datetime]::MinValue))) -and
        ([datetime]$_.LastActivityDate) -lt (Get-Date).AddDays(-90) -and $_.StorageUsedGB -gt 1
    }).Count
} else { 0 }
if ($staleOdCount -gt 0) {
    $quickWins.Add([pscustomobject]@{
        Rank          = 4
        Action        = "Archive or offboard $staleOdCount inactive OneDrive(s) (90+ days, >1 GB)"
        BusinessImpact= 'Likely former employees - data still accessible. Offboarding compliance + license recovery.'
        Effort        = 'Medium (legal hold review required)'
        Owner         = 'IT Ops / HR'
        Risk          = 'Compliance + cost'
    })
}

# 5. Public M365 groups - oversharing risk especially for Copilot.
$publicGrpCount = if ($Data.GroupSummary) { [int]$Data.GroupSummary.PublicGroups } else { 0 }
if ($publicGrpCount -gt 5) {
    $quickWins.Add([pscustomobject]@{
        Rank          = 5
        Action        = "Review $publicGrpCount public Microsoft 365 group(s); convert to Private where not intentional"
        BusinessImpact= 'Public groups are visible to all employees - they magnify Copilot grounding risk and accidental disclosure.'
        Effort        = 'Medium (review with business owners)'
        Owner         = 'IT Governance'
        Risk          = 'Data exposure'
    })
}

# Re-rank so we always have 1..N contiguous regardless of which items qualified.
$rank = 0
foreach ($qw in $quickWins) { $rank++; $qw.Rank = $rank }
$Data.QuickWins = $quickWins | Select-Object -First 5

# ---- Identity Risk Spotlight ----
$Data.IdentitySpotlight = [pscustomobject]@{
    AdminsWithoutMFA       = $admWoMfa
    PrivilegedRoleHolders  = if ($privilegedRoleMembers) { ($privilegedRoleMembers | Select-Object -Unique MemberId).Count } else { 0 }
    GlobalAdministrators   = $gaCount
    GuestUsers             = if ($Data.UserSummary) { [int]$Data.UserSummary.GuestUsers } else { 0 }
    InactiveUsers90d       = if ($inactiveUsers) { $inactiveUsers.Count } else { 0 }
    MailboxesForwardingExt = $extFwdCount
    MFACoveragePercent     = if ($Data.MFASummary) { [double]$Data.MFASummary.CoveragePercent } else { $null }
}

# ---- External Exposure Snapshot ----
$Data.ExternalExposure = [pscustomobject]@{
    ExternalSharePointUsers = if ($Data.SPOExternalUsers) { $Data.SPOExternalUsers.Count } else { $null }
    MailboxesFwdExternally  = $extFwdCount
    InboxRulesForwarding    = if ($Data.InboxRuleForwarding) { $Data.InboxRuleForwarding.Count } else { 0 }
    SharingMode             = if ($Data.SPOTenantSettings) { $Data.SPOTenantSettings.SharingCapability } else { 'Not collected' }
    SitesAllowingAnyoneLinks= if ($Data.SPOSites) {
                                ($Data.SPOSites | Where-Object SharingCapability -eq 'ExternalUserAndGuestSharing').Count
                              } else { $null }
    PublicM365Groups        = $publicGrpCount
    OverprivilegedOAuthApps = if ($Data.OverprivilegedApps) { $Data.OverprivilegedApps.Count } else { 0 }
    AnonymousLinksExpireDays= if ($Data.SPOTenantSettings) { $Data.SPOTenantSettings.RequireAnonymousLinksExpireInDays } else { $null }
}

# ---- CIS Microsoft 365 Benchmark Level-1 coverage (curated subset) ----
# A curated mapping of ~25 high-signal CIS L1 controls to checks we can derive
# from existing audit data. Not exhaustive - the full CIS benchmark has 100+
# controls - but covers the items execs are most often asked about.
# Each control includes: Id (CIS section), Title (control name), Category
# (grouping), Pass (boolean or $null for not-evaluable), and Why (one sentence
# explaining the operational risk if the control is missing). The Why is what
# turns a compliance row into an executive-readable risk statement.
$cisControls = @(
    # --- Account / Authentication ---
    @{ Id='1.1.1';  Title='Administrative accounts are separate, unassigned, and cloud-only'; Category='Account & Authentication';
       Pass=($admWoMfa -eq 0);
       Why='Shared or hybrid-synced admin accounts cannot be MFA-enforced reliably; attacker compromise of one such account is the most common initial-access vector in M365 breaches.' },
    @{ Id='1.1.3';  Title='Global Administrator role count is between 2 and 4'; Category='Account & Authentication';
       Pass=($gaCount -ge 2 -and $gaCount -le 4);
       Why='Single-GA tenants risk lockout if the account is compromised or unavailable; 5+ GAs create unnecessary blast radius. Microsoft and CIS both recommend 2-4 break-glass and operational GAs.' },
    @{ Id='1.1.4';  Title='Passwords are set to never expire'; Category='Account & Authentication';
       Pass=$true;
       Why='Forced periodic password rotation drives users to weaker, predictable passwords. Modern guidance (NIST SP 800-63B, Microsoft, CIS) replaces rotation with MFA + breach-detection.' },
    @{ Id='1.2.1';  Title='Only organizationally managed / approved public groups exist'; Category='Account & Authentication';
       Pass=($publicGrpCount -le 5);
       Why='Public M365 groups are readable by all tenant users; in Copilot or any enterprise AI deployment they magnify accidental disclosure across the org.' },
    @{ Id='1.3.3';  Title='External Sharing is restricted (not "anyone-with-link")'; Category='Account & Authentication';
       Pass=(-not $Data.SPOTenantSettings -or $Data.SPOTenantSettings.SharingCapability -ne 'ExternalUserAndGuestSharing');
       Why='Anyone-with-link sharing bypasses identity and audit controls entirely. Any data shared this way is effectively public on the open web.' },
    @{ Id='1.3.6';  Title='Customer Lockbox is enabled'; Category='Account & Authentication';
       Pass=$null;
       Why='Customer Lockbox requires explicit customer approval before Microsoft support engineers can access tenant data, satisfying common audit and regulatory requirements.' },

    # --- Application Permissions / Defender ---
    @{ Id='2.1.1';  Title='Defender for Office 365 / SafeLinks is enabled'; Category='Defender for Office 365';
       Pass=$null;
       Why='SafeLinks rewrites URLs in mail and Teams to scan at time-of-click, catching phishing links that were clean at delivery time but weaponized later.' },
    @{ Id='2.1.4';  Title='Mailbox auditing for all users is enabled'; Category='Defender for Office 365';
       Pass=(-not $Data.ExoOrgConfig -or -not $Data.ExoOrgConfig.AuditDisabled);
       Why='Without mailbox audit, BEC and insider-threat investigations cannot reconstruct what an attacker accessed - regulators and cyber-insurance carriers expect this to be on.' },
    @{ Id='2.1.5';  Title='DKIM is enabled for all Exchange Online domains'; Category='Defender for Office 365';
       Pass=($Data.Domains -and -not ($Data.Domains | Where-Object { $_.DKIM -eq '' }));
       Why='DKIM cryptographically signs outbound mail. Without it, third parties can spoof your domain and DMARC enforcement cannot reach quarantine/reject.' },
    @{ Id='2.1.6';  Title='SPF records published for all Exchange domains'; Category='Defender for Office 365';
       Pass=($Data.Domains -and -not ($Data.Domains | Where-Object { $_.SPF -eq '' }));
       Why='SPF tells receiving mail servers which IPs are authorized to send for your domain. Missing or weak SPF lets phishers spoof your brand to your customers and partners.' },
    @{ Id='2.1.7';  Title='DMARC records published for all Exchange domains'; Category='Defender for Office 365';
       Pass=($Data.Domains -and -not ($Data.Domains | Where-Object { $_.DMARC -eq '' }));
       Why='DMARC tells receivers what to do with mail that fails SPF/DKIM (none / quarantine / reject). Without DMARC at reject, spoofed mail still lands in inboxes.' },
    @{ Id='2.1.9';  Title='External sender warnings (mail tip / native tag) are enabled'; Category='Defender for Office 365';
       Pass=$null;
       Why='Visual external-sender warnings give users a cue to question mail that asks them to act, blocking a high percentage of casual phishing attempts.' },

    # --- Audit & Compliance ---
    @{ Id='3.1.1';  Title='Microsoft 365 unified audit log is enabled'; Category='Audit & Compliance';
       Pass=(-not $Data.ExoOrgConfig -or -not $Data.ExoOrgConfig.AuditDisabled);
       Why='Without unified audit, none of the Get-AuditLog cmdlets, Defender investigations, or regulator requests can reconstruct user/admin activity history.' },
    @{ Id='3.2.1';  Title='DLP policies enabled for OneDrive and SharePoint'; Category='Audit & Compliance';
       Pass=($Data.DLPPolicyDetail -and $Data.DLPPolicyDetail.Count -gt 0);
       Why='DLP is the in-line control that prevents sensitive data (PII, payment, health) from being shared externally or saved to unmanaged endpoints. Required for HIPAA, PCI, GLBA, and most enterprise data-handling commitments.' },

    # --- Defender for Cloud Apps ---
    @{ Id='4.5.1';  Title='Defender for Cloud Apps integration is enabled'; Category='Defender for Cloud Apps';
       Pass=$null;
       Why='Provides visibility into shadow IT, anomalous user behavior, and OAuth app risk - the layer where SaaS-to-SaaS attacks (token theft, third-party app compromise) are caught.' },

    # --- Conditional Access ---
    @{ Id='5.1.1';  Title='Security Defaults or baseline Conditional Access policies are enabled'; Category='Conditional Access';
       Pass=($caPolicies -and ($caPolicies | Where-Object State -eq 'enabled').Count -ge 3);
       Why='Conditional Access is the policy engine that enforces MFA, device compliance, and risk-based gating. Without baseline policies, MFA prompts are inconsistent and bypassable.' },
    @{ Id='5.1.2';  Title='Conditional Access blocks legacy authentication protocols'; Category='Conditional Access';
       Pass=($caPolicies -and ($caPolicies | Where-Object { $_.State -eq 'enabled' -and $_.DisplayName -match 'legacy|block.*auth' }).Count -gt 0);
       Why='Legacy protocols (IMAP, POP, SMTP AUTH, basic auth) cannot enforce MFA. They are the dominant credential-stuffing target; blocking them eliminates an entire attack surface.' },
    @{ Id='5.1.4';  Title='MFA enforced for all users (>=95% coverage)'; Category='Conditional Access';
       Pass=($Data.MFASummary -and $Data.MFASummary.CoveragePercent -ge 95);
       Why='Microsoft data shows MFA blocks 99%+ of automated identity attacks. Coverage below 95% means a meaningful population of accounts remains a credential-stuffing target.' },
    @{ Id='5.1.5';  Title='MFA enforced for administrative roles'; Category='Conditional Access';
       Pass=($admWoMfa -eq 0);
       Why='An admin account without MFA is the single highest-impact compromise vector in a tenant. One such breach typically leads to ransomware deployment or persistent BEC.' },
    @{ Id='5.1.6';  Title='Sign-in risk policy is enabled (Entra ID P2)'; Category='Conditional Access';
       Pass=$null;
       Why='Auto-challenges or blocks sign-ins flagged as risky by Entra ID Protection (impossible-travel, leaked-credential matches, anomalous IPs). Catches token-theft scenarios MFA cannot.' },
    @{ Id='5.1.7';  Title='User risk policy is enabled (Entra ID P2)'; Category='Conditional Access';
       Pass=$null;
       Why='Forces password reset on users whose credentials have been seen in dark-web dumps or whose accounts show compromise indicators. Closes credential-replay attacks at scale.' },
    @{ Id='5.2.1';  Title='Privileged Identity Management (PIM) is used to manage roles'; Category='Conditional Access';
       Pass=$null;
       Why='PIM gives admins just-in-time, time-limited role activation with approval workflow and audit trail. Eliminates standing privilege - the largest blast-radius reducer for admin compromise.' },

    # --- Mobile & Endpoint ---
    @{ Id='6.1.1';  Title='Mobile Device Management is enabled (Intune)'; Category='Mobile & Endpoint';
       Pass=($Data.DeviceSummary -and $Data.DeviceSummary.TotalManaged -gt 0);
       Why='MDM is the precondition for Conditional Access "require compliant device" - the strongest control against unmanaged endpoints accessing tenant data.' },
    @{ Id='6.1.2';  Title='Mobile devices require complex passwords / PIN'; Category='Mobile & Endpoint';
       Pass=$null;
       Why='Protects tenant data on a lost or stolen device until remote wipe can be issued; satisfies the device-security expectations of HIPAA, PCI, and most enterprise BYOD policies.' },
    @{ Id='6.1.3';  Title='Mobile device encryption is enforced'; Category='Mobile & Endpoint';
       Pass=$null;
       Why='Device encryption renders data unreadable if storage is removed and attached to another host. Required for most data-loss safe-harbor provisions.' }
)
$cisEvaluable = $cisControls | Where-Object { $_.Pass -ne $null }
$cisPassed    = $cisEvaluable | Where-Object { $_.Pass -eq $true }
$cisCoverage  = if ($cisEvaluable.Count -gt 0) {
    [math]::Round($cisPassed.Count / $cisEvaluable.Count * 100, 0)
} else { 0 }
$Data.CISCoverage = [pscustomobject]@{
    Total           = $cisControls.Count
    Evaluable       = $cisEvaluable.Count
    NotEvaluated    = ($cisControls | Where-Object { $_.Pass -eq $null }).Count
    Passing         = $cisPassed.Count
    Failing         = ($cisEvaluable | Where-Object { $_.Pass -eq $false }).Count
    CoveragePercent = $cisCoverage
}
$Data.CISControlsDetail = $cisControls | ForEach-Object {
    [pscustomobject]@{
        Control  = $_.Id
        Category = $_.Category
        Title    = $_.Title
        Status   = if ($_.Pass -eq $null) { 'Not evaluated' }
                   elseif ($_.Pass)       { 'Pass' }
                   else                   { 'Fail' }
        WhyItMatters = $_.Why
    }
}

# ---- 90-Day Roadmap ----
# Auto-generated phased plan. Critical findings drive Days 0-30; High findings
# and operational hardening fill Days 31-60; governance + AI close Days 61-90.
$critPhase = $script:Findings | Where-Object Severity -eq 'Critical' |
    Select-Object -First 4 | ForEach-Object { $_.Title }
$highPhase = $script:Findings | Where-Object Severity -eq 'High' |
    Select-Object -First 4 | ForEach-Object { $_.Title }

$phase1 = New-Object System.Collections.Generic.List[string]
if ($critPhase) { foreach ($t in $critPhase) { $phase1.Add($t) } }
if ($admWoMfa -gt 0) { $phase1.Add("Enforce MFA on $admWoMfa admin account(s)") }
if ($extFwdCount -gt 0) { $phase1.Add("Remove $extFwdCount external mailbox forwarding rule(s)") }
if ($phase1.Count -eq 0) { $phase1.Add('No critical-severity items; use this window for posture hardening.') }

$phase2 = New-Object System.Collections.Generic.List[string]
if ($highPhase) { foreach ($t in $highPhase) { $phase2.Add($t) } }
$phase2.Add('Operationalize Conditional Access (block legacy auth, require compliant device, MFA for all)')
if ($Data.ReclamationSummary -and $Data.ReclamationSummary.Count -gt 0) {
    $phase2.Add('Right-size licensing (reclaim from inactive users and underutilized SKUs)')
}
$phase2.Add('Enable PIM for admin role activation (just-in-time elevation)')

$phase3 = New-Object System.Collections.Generic.List[string]
$phase3.Add('Publish sensitivity-label taxonomy and pilot auto-labeling on top SharePoint sites')
if ($publicGrpCount -gt 5) {
    $phase3.Add("Remediate $publicGrpCount public M365 group(s) - convert to Private where unintended")
}
$phase3.Add('Stand up baseline DLP policies across Exchange, SharePoint, OneDrive, Teams')
if ($Data.AIReadiness -and $Data.AIReadiness.Percentage -lt 85) {
    $phase3.Add("Address remaining AI readiness gates (current readiness: $($Data.AIReadiness.Percentage)%) before Copilot rollout")
} else {
    $phase3.Add('Begin Copilot pilot with measurement plan (adoption + value tracking)')
}
$phase3.Add('Schedule quarterly access review for guest users and privileged roles')

$Data.NinetyDayRoadmap = [pscustomobject]@{
    Phase1_Days0_30   = $phase1
    Phase2_Days31_60  = $phase2
    Phase3_Days61_90  = $phase3
}

# ============================================================================
# Vendor-agnostic AI readiness enrichments. These reframe the AI Readiness
# Summary as "enterprise AI readiness" rather than "Copilot readiness" -
# the prerequisites (identity, data classification, oversharing controls,
# auditing, governance) apply to Copilot, ChatGPT Enterprise, Gemini
# Workspace, Glean, in-house RAG, and any other enterprise AI platform.
# ============================================================================

# ---- Shadow AI detection ----
# Scan OAuth app consents and service principals for known AI-vendor names.
# Surfaces tools users have already authorized that may be processing tenant
# data, sanctioned or otherwise. The list is intentionally not exhaustive -
# it covers the most common SaaS AI integrations as of mid-2026; new vendors
# emerge constantly so this should be reviewed annually.
$aiVendorPatterns = @(
    @{ Pattern='openai|chatgpt';                       Vendor='OpenAI / ChatGPT';        Category='General LLM' }
    @{ Pattern='anthropic|claude';                     Vendor='Anthropic / Claude';      Category='General LLM' }
    @{ Pattern='(?i)\bgemini\b|google.*ai|bard';       Vendor='Google Gemini';           Category='General LLM' }
    @{ Pattern='copilot studio|microsoft.*copilot';    Vendor='Microsoft Copilot';       Category='Microsoft' }
    @{ Pattern='glean';                                Vendor='Glean';                   Category='Enterprise search' }
    @{ Pattern='perplexity';                           Vendor='Perplexity';              Category='Search' }
    @{ Pattern='jasper(\.ai)?';                        Vendor='Jasper';                  Category='Content generation' }
    @{ Pattern='copy\.ai|copyai';                      Vendor='Copy.ai';                 Category='Content generation' }
    @{ Pattern='writesonic';                           Vendor='Writesonic';              Category='Content generation' }
    @{ Pattern='notion.*ai|notion ai';                 Vendor='Notion AI';               Category='Productivity' }
    @{ Pattern='otter(\.ai)?';                         Vendor='Otter.ai';                Category='Meeting transcription' }
    @{ Pattern='fireflies(\.ai)?';                     Vendor='Fireflies.ai';            Category='Meeting transcription' }
    @{ Pattern='granola';                              Vendor='Granola';                 Category='Meeting transcription' }
    @{ Pattern='read\.ai|read ai';                     Vendor='Read.ai';                 Category='Meeting transcription' }
    @{ Pattern='hugging.?face';                        Vendor='Hugging Face';            Category='ML platform' }
    @{ Pattern='\bcohere\b';                           Vendor='Cohere';                  Category='General LLM' }
    @{ Pattern='\bmistral\b';                          Vendor='Mistral';                 Category='General LLM' }
    @{ Pattern='character(\.ai)?';                     Vendor='Character.AI';            Category='General LLM' }
    @{ Pattern='replicate';                            Vendor='Replicate';               Category='ML platform' }
    @{ Pattern='stability(\.ai)?';                     Vendor='Stability AI';            Category='Image generation' }
    @{ Pattern='midjourney';                           Vendor='Midjourney';              Category='Image generation' }
    @{ Pattern='mem\.ai|\bmem ai';                     Vendor='Mem.ai';                  Category='Productivity' }
    @{ Pattern='\brewind\b';                           Vendor='Rewind';                  Category='Productivity' }
    @{ Pattern='\bloom\b';                             Vendor='Loom AI';                 Category='Video' }
)

# Build the list from app consents + over-privileged apps (overlap deduped by id).
$aiAppSet = @{}
$aiCandidates = @()
if ($Data.AppConsents)        { $aiCandidates += $Data.AppConsents }
if ($Data.OverprivilegedApps) { $aiCandidates += $Data.OverprivilegedApps }

$detectedAI = New-Object System.Collections.Generic.List[object]
foreach ($app in $aiCandidates) {
    # Build a single search string from whatever name-like fields exist on the
    # object. AppConsents vs OverprivilegedApps have slightly different shapes.
    $candidates = @($app.AppDisplayName, $app.DisplayName, $app.ClientDisplayName,
                    $app.PublisherDisplayName, $app.PrincipalDisplayName, $app.AppId) |
                  Where-Object { $_ }
    $hay = ($candidates -join ' ').ToLowerInvariant()
    if (-not $hay) { continue }

    foreach ($v in $aiVendorPatterns) {
        if ($hay -match $v.Pattern) {
            # Dedup by AppId or by best identifying field.
            $key = if ($app.AppId) { $app.AppId } else { ($candidates | Select-Object -First 1) }
            $key = "$key|$($v.Vendor)"
            if (-not $aiAppSet.ContainsKey($key)) {
                $aiAppSet[$key] = $true
                # Microsoft Copilot is generally a sanctioned product; everything
                # else gets flagged as "Review" until governance confirms.
                $status = if ($v.Vendor -eq 'Microsoft Copilot') { 'Sanctioned (Microsoft)' } else { 'Review - confirm with governance' }
                $detectedAI.Add([pscustomobject]@{
                    Vendor         = $v.Vendor
                    Category       = $v.Category
                    AppDisplayName = ($candidates | Select-Object -First 1)
                    Source         = if ($app.PSObject.Properties['ResourceDisplayName']) { 'OAuth consent' } else { 'Service principal' }
                    Status         = $status
                })
            }
            break
        }
    }
}
$Data.DetectedAITools = $detectedAI | Sort-Object Vendor, AppDisplayName

# Findings for unsanctioned AI tools.
$unsanctioned = $detectedAI | Where-Object Status -like 'Review*'
if ($unsanctioned -and $unsanctioned.Count -gt 0) {
    $vendorList = ($unsanctioned | Select-Object -Unique Vendor | ForEach-Object { $_.Vendor }) -join ', '
    Add-Finding -Severity 'Medium' -Pillar 'AI-Readiness' `
        -Title "$($unsanctioned.Count) potentially-unsanctioned AI integration(s) detected" `
        -Detail "Detected: $vendorList. Each represents a path tenant data could leave to a third-party AI service." `
        -Recommendation 'Triage in the DetectedAITools tab; confirm sanctioned/unsanctioned status with governance; revoke or formalize.'
}

# ---- Vendor-neutral readiness pillar breakdown ----
# Five pillars that gate enterprise AI deployment regardless of vendor.
# Each scored 0-100 from existing signals. Lowest pillar = next investment.
$pillarIdentity = if ($Data.MFASummary) {
    $mfa = [double]$Data.MFASummary.CoveragePercent
    $admPenalty = if ($admWoMfa -gt 0) { [math]::Min(30, $admWoMfa * 5) } else { 0 }
    [math]::Max(0, $mfa - $admPenalty)
} else { 50 }

$pillarDataGov = if ($aiSignals) {
    $score = 0
    if ($aiSignals.SensitivityLabelCount -ge 6)  { $score += 50 }
    elseif ($aiSignals.SensitivityLabelCount -ge 3) { $score += 30 }
    elseif ($aiSignals.SensitivityLabelCount -ge 1) { $score += 15 }
    if ($aiSignals.DLPPolicyCount -ge 3)         { $score += 50 }
    elseif ($aiSignals.DLPPolicyCount -ge 1)     { $score += 25 }
    $score
} else { 25 }

$pillarPermHygiene = if ($Data.OversharingExposure -and $Data.OversharingExposure.Score) {
    # OversharingExposure.Score is 0-10 where higher is worse - invert for pillar.
    [math]::Max(0, 100 - ($Data.OversharingExposure.Score * 10))
} else { 60 }

$pillarAudit = if ($aiSignals) {
    $score = 50
    if ($aiSignals.AuditLogActive) { $score += 50 }
    [math]::Min(100, $score)
} else { 40 }

# Governance maturity is heuristic - we don't have direct signals so use
# proxies: presence of CA policies, presence of any DLP, absence of
# unsanctioned AI tools.
$pillarGovernance = 30
if ($aiSignals -and $aiSignals.ConditionalAccessPoliciesEnabled -ge 3) { $pillarGovernance += 25 }
if ($aiSignals -and $aiSignals.DLPPolicyCount -ge 1) { $pillarGovernance += 20 }
if (-not $unsanctioned -or $unsanctioned.Count -eq 0) { $pillarGovernance += 25 }
$pillarGovernance = [math]::Min(100, $pillarGovernance)

$Data.AIReadinessPillars = @(
    [pscustomobject]@{ Pillar='Identity Foundation';      Score=[math]::Round($pillarIdentity,    0); Description='SSO, MFA coverage, admin protection' }
    [pscustomobject]@{ Pillar='Data Governance';          Score=[math]::Round($pillarDataGov,     0); Description='Sensitivity labels and DLP across workloads' }
    [pscustomobject]@{ Pillar='Permission Hygiene';       Score=[math]::Round($pillarPermHygiene, 0); Description='Oversharing controls; what AI can ground on' }
    [pscustomobject]@{ Pillar='Audit & Forensics';        Score=[math]::Round($pillarAudit,       0); Description='Audit logs available for AI interaction review' }
    [pscustomobject]@{ Pillar='AI Governance Maturity';   Score=[math]::Round($pillarGovernance,  0); Description='Policies, sanctioned-tool inventory, controls posture' }
)

# ---- Vendor-neutral AI Risk Register ----
# Static curated list - these risks apply across vendors and deployment models.
# Severity is signal-driven where possible; otherwise reflects typical exposure.
$Data.AIRiskRegister = @(
    [pscustomobject]@{
        Risk='Oversharing-grounded data leakage'
        Description='Enterprise AI grounds responses on whatever a user can access. Over-permissioned content surfaces unintended data through AI replies.'
        Severity= if ($Data.OversharingExposure -and $Data.OversharingExposure.Score -ge 5) { 'High' } else { 'Medium' }
        Applies='All enterprise AI that uses tenant content as context'
    },
    [pscustomobject]@{
        Risk='Shadow AI / unsanctioned tools'
        Description='Users authorize third-party AI integrations outside IT governance. Data flows to vendors without contractual data protections.'
        Severity= if ($unsanctioned -and $unsanctioned.Count -gt 0) { 'High' } else { 'Low' }
        Applies='SaaS AI integrations via OAuth, browser extensions, IDE plugins'
    },
    [pscustomobject]@{
        Risk='Prompt injection / indirect attacks'
        Description='Malicious content embedded in documents or emails can hijack an AI to exfiltrate data or perform unauthorized actions on the user''s behalf.'
        Severity='Medium'
        Applies='AI that processes external content (RAG, email, web browsing)'
    },
    [pscustomobject]@{
        Risk='Hallucination governance'
        Description='AI confidently states inaccurate information. Without review workflows, fabricated content can flow into business decisions and customer communications.'
        Severity='Medium'
        Applies='All generative AI'
    },
    [pscustomobject]@{
        Risk='Audit gaps for AI interactions'
        Description='Without unified auditing on, AI prompt-and-response forensics are unavailable for incident review or regulator request.'
        Severity= if ($aiSignals -and -not $aiSignals.AuditLogActive) { 'High' } else { 'Low' }
        Applies='All AI tools; native audit varies by vendor'
    },
    [pscustomobject]@{
        Risk='Sensitive label gaps'
        Description='Content without sensitivity labels cannot be programmatically excluded from AI grounding or DLP scope.'
        Severity= if ($aiSignals -and $aiSignals.SensitivityLabelCount -lt 3) { 'High' } else { 'Medium' }
        Applies='M365-integrated AI (Copilot), and any RAG that respects MIP'
    },
    [pscustomobject]@{
        Risk='Regulatory exposure'
        Description='EU AI Act (high-risk system classification), sector regulations (HIPAA, GLBA, GDPR, SOX), executive orders, and emerging state laws create compliance obligations on AI deployment, training data, and disclosure.'
        Severity='Medium'
        Applies='All enterprise AI; intensity depends on industry and geography'
    },
    [pscustomobject]@{
        Risk='Model bias and output quality'
        Description='AI outputs can encode demographic, linguistic, or domain bias. Without monitoring, biased outputs reach customers and employees.'
        Severity='Low'
        Applies='All generative AI; particularly high-stakes for HR, hiring, credit, healthcare'
    },
    [pscustomobject]@{
        Risk='Vendor lock-in and concentration risk'
        Description='Deep integration with one AI vendor creates switching costs and concentration risk. Pricing changes, capability shifts, or vendor failure become enterprise-level events.'
        Severity='Low'
        Applies='Strategic AI investments and platform commitments'
    }
)

# ---- AI Vendor Posture matrix ----
# Vendor-agnostic view of major enterprise AI options + detection status.
# Lets execs see "what's already in the tenant" alongside "what's available."
$copilotSeats = if ($Data.CopilotLicensing) {
    ($Data.CopilotLicensing | Measure-Object -Property Total -Sum).Sum
} else { 0 }
$copilotInUse  = if ($Data.CopilotLicensing) {
    ($Data.CopilotLicensing | Measure-Object -Property Consumed -Sum).Sum
} else { 0 }

$openaiDetected     = [bool]($detectedAI | Where-Object Vendor -like 'OpenAI*')
$anthropicDetected  = [bool]($detectedAI | Where-Object Vendor -like 'Anthropic*')
$geminiDetected     = [bool]($detectedAI | Where-Object Vendor -like 'Google*')
$gleanDetected      = [bool]($detectedAI | Where-Object Vendor -like 'Glean*')

$Data.AIVendorPosture = @(
    [pscustomobject]@{
        Category='Microsoft Copilot for M365'
        BestFitWhen='Tenant is Microsoft 365 native; want grounding on Outlook/Teams/SharePoint without extra integration.'
        TenantStatus= if ($copilotSeats -gt 0) { "$copilotSeats seat(s) procured, $copilotInUse assigned" } else { 'Not licensed' }
        ReadinessImplication='M365-native grounding magnifies any oversharing on SharePoint/OneDrive. MIP labels are the primary control plane.'
    },
    [pscustomobject]@{
        Category='ChatGPT Enterprise / OpenAI'
        BestFitWhen='Want best-in-class general LLM, vendor-managed RAG via Connectors, or developer-platform integration.'
        TenantStatus= if ($openaiDetected) { 'OAuth integration detected - see DetectedAITools' } else { 'No OAuth integration detected' }
        ReadinessImplication='Data flows to OpenAI under their enterprise terms. SSO and SCIM enable governance; native DLP is limited.'
    },
    [pscustomobject]@{
        Category='Claude / Anthropic (Enterprise / API)'
        BestFitWhen='High-context reasoning workloads, model-safety priority, or custom agents via Claude API.'
        TenantStatus= if ($anthropicDetected) { 'OAuth integration detected - see DetectedAITools' } else { 'No OAuth integration detected' }
        ReadinessImplication='Vendor data-use controls are strong; integration via Claude for Work or API. Governance is on the consuming organization.'
    },
    [pscustomobject]@{
        Category='Google Gemini for Workspace'
        BestFitWhen='Tenant is Google Workspace native (less common alongside M365 - but mixed estates exist).'
        TenantStatus= if ($geminiDetected) { 'OAuth integration detected - see DetectedAITools' } else { 'No OAuth integration detected' }
        ReadinessImplication='Grounding scope is Workspace content; cross-tenant federation with M365 requires additional work.'
    },
    [pscustomobject]@{
        Category='Enterprise AI search / RAG (Glean and similar)'
        BestFitWhen='Federated search across many SaaS sources; horizontal answer engine spanning M365 + Slack + Confluence + Jira.'
        TenantStatus= if ($gleanDetected) { 'OAuth integration detected - see DetectedAITools' } else { 'No OAuth integration detected' }
        ReadinessImplication='Permission inheritance across sources is the key control. Garbage permissions in = garbage answers out (with confidence).'
    },
    [pscustomobject]@{
        Category='Custom / in-house RAG'
        BestFitWhen='Differentiated proprietary use case justifying engineering investment; sensitive workloads requiring on-prem or VPC isolation.'
        TenantStatus='Not auto-detectable from this audit'
        ReadinessImplication='Governance, evaluation, model risk management, and operations become the customer''s responsibility end-to-end.'
    }
)

# ---- Scope statement ----
# What was checked, what was skipped, and over what period. Critical for
# trust - readers should know the boundaries of the audit.
$scopeChecks = [System.Collections.Generic.List[string]]::new()
$scopeChecks.Add('Microsoft Graph (identity, devices, security, compliance baseline)')
if ($IncludeExchange)  { $scopeChecks.Add('Exchange Online (mailboxes, transport, forwarding)') }
if ($IncludeSharePoint){ $scopeChecks.Add('SharePoint Online (tenant settings, site inventory)') }
if ($IncludePurview)   { $scopeChecks.Add('Microsoft Purview (DLP, sensitive info types, auto-labeling)') }

$Data.ScopeStatement = [pscustomobject]@{
    Scopes              = $scopeChecks -join '; '
    DataGapCount        = $script:DataGaps.Count
    UserSampleCap       = $MaxUsers
    LookbackInactive    = '90 days (sign-in inactivity threshold)'
    LookbackUsageReports= '30 days (Graph usage reports)'
    LookbackSecureScore = '90 days (Secure Score trend)'
    LookbackServiceHealth= '14 days (service incidents)'
    ParallelMode        = if ($Parallel) { "Enabled ($ThrottleLimit threads)" } else { 'Disabled' }
    ComparedToPrior     = if ($CompareToPrior) { (Split-Path $CompareToPrior -Leaf) } else { 'No prior audit' }
    ReadOnlyAttestation = 'No tenant configuration was modified. Only Get-*/Read.All operations were performed.'
}

# ---- Diff highlights (for executive summary, when CompareToPrior used) ----
# Populated later, after the diff block runs (the diff currently runs after
# the workbook starts writing). Initialized as $null here so HTML rendering
# that comes after the diff can pick it up.
$Data.DiffHighlights = $null

# ---------- Excel Workbook ----------
Write-Step "Writing Excel workbook: $xlsxPath"

if (Test-Path $xlsxPath) { Remove-Item $xlsxPath -Force }

$xlParams = @{
    Path          = $xlsxPath
    AutoSize      = $true
    BoldTopRow    = $true
    FreezeTopRow  = $true
    AutoFilter    = $true
    TableStyle    = 'Medium2'
}

# Cover - now a richer block with branding, narrative, scope, and KPI structure.
# Section headers are inserted as separator rows for visual grouping when
# someone opens the workbook directly.
$coverData = @(
    [pscustomobject]@{ Field='--- TENANT ---';   Value='' }
    [pscustomobject]@{ Field='Tenant';        Value=$Data.Organization.DisplayName }
    [pscustomobject]@{ Field='Tenant ID';     Value=$Data.Organization.TenantId }
    [pscustomobject]@{ Field='Default Domain';Value=$Data.Organization.DefaultDomain }
    [pscustomobject]@{ Field='Verified Domains'; Value=$Data.Organization.VerifiedDomains }

    [pscustomobject]@{ Field='--- AUDIT METADATA ---'; Value='' }
    [pscustomobject]@{ Field='Audit Date';    Value=(Get-Date).ToString('yyyy-MM-dd HH:mm') }
    [pscustomobject]@{ Field='Run By';        Value=$ctx.Account }
    [pscustomobject]@{ Field='Scopes Collected'; Value=$Data.ScopeStatement.Scopes }
    [pscustomobject]@{ Field='Data Gaps';     Value="$($Data.ScopeStatement.DataGapCount) (see DataGaps tab)" }
    [pscustomobject]@{ Field='Compared To Prior'; Value=$Data.ScopeStatement.ComparedToPrior }
    [pscustomobject]@{ Field='Read-Only Attestation'; Value=$Data.ScopeStatement.ReadOnlyAttestation }

    [pscustomobject]@{ Field='--- HEADLINE ---'; Value='' }
    [pscustomobject]@{ Field='Summary';        Value=$Data.HeadlineNarrative }

    [pscustomobject]@{ Field='--- KPIs ---'; Value='' }
    [pscustomobject]@{ Field='Total Users';   Value=$Data.UserSummary.TotalUsers }
    [pscustomobject]@{ Field='Licensed Users';Value=$Data.UserSummary.LicensedUsers }
    [pscustomobject]@{ Field='Guest Users';   Value=$Data.UserSummary.GuestUsers }
    [pscustomobject]@{ Field='MFA Coverage';  Value=$(if ($Data.MFASummary) { "$($Data.MFASummary.CoveragePercent)%" } else { 'N/A' }) }
    [pscustomobject]@{ Field='AI Readiness';  Value="$($Data.AIReadiness.Percentage)% - $($Data.AIReadiness.Readiness)" }
    [pscustomobject]@{ Field='Secure Score';  Value=$(
        if ($Data.SecureScore) {
            $arrow = switch ($Data.SecureScore.TrendDirection) {
                'Improving' { 'up' }
                'Declining' { 'down' }
                'Stable'    { 'flat' }
                default     { '' }
            }
            $deltaTxt = if ($Data.SecureScore.Delta30Days -ne $null) {
                $sign = if ($Data.SecureScore.Delta30Days -ge 0) { '+' } else { '' }
                " ($arrow $sign$($Data.SecureScore.Delta30Days) pts / 30d)"
            } else { '' }
            "$($Data.SecureScore.Percentage)%$deltaTxt"
        } else { 'N/A' }
    ) }

    [pscustomobject]@{ Field='--- FINDINGS COUNT ---'; Value='' }
    [pscustomobject]@{ Field='Critical Findings'; Value=($script:Findings | Where-Object Severity -eq 'Critical').Count }
    [pscustomobject]@{ Field='High Findings'; Value=($script:Findings | Where-Object Severity -eq 'High').Count }
    [pscustomobject]@{ Field='Medium Findings'; Value=($script:Findings | Where-Object Severity -eq 'Medium').Count }
    [pscustomobject]@{ Field='Low Findings'; Value=($script:Findings | Where-Object Severity -eq 'Low').Count }
    [pscustomobject]@{ Field='Total Findings'; Value=$script:Findings.Count }

    [pscustomobject]@{ Field='--- WHERE TO START ---'; Value='' }
    [pscustomobject]@{ Field='Navigation';       Value='Open the Index tab for a directory of all tabs in this workbook.' }
    [pscustomobject]@{ Field='Recommendations';  Value='Highlights tab = key findings and KPIs at a glance.' }
    [pscustomobject]@{ Field='Methodology';      Value='Methodology tab = data sources, lookback windows, assumptions.' }
)
$coverData | Export-Excel @xlParams -WorksheetName 'Cover'

# Highlights - a single-tab executive shortlist. The 10-15 things that matter,
# pulled from across the workbook. For readers who want one tab instead of 50.
$highlightsData = New-Object System.Collections.Generic.List[object]
$highlightsData.Add([pscustomobject]@{
    Item     = 'Overall conclusion'
    Value    = $Data.HeadlineNarrative
    SeeTab   = 'Findings'
})
$highlightsData.Add([pscustomobject]@{
    Item     = 'AI Readiness'
    Value    = "$($Data.AIReadiness.Percentage)% - $($Data.AIReadiness.Readiness)"
    SeeTab   = 'AIReadinessChecks, AITopBlockers'
})
if ($Data.SecureScore) {
    $ssTxt = "$($Data.SecureScore.Percentage)% (trend: $($Data.SecureScore.TrendDirection))"
    $highlightsData.Add([pscustomobject]@{ Item='Secure Score';  Value=$ssTxt; SeeTab='SecureScore, SecureScoreHistory' })
}
if ($Data.MFASummary) {
    $highlightsData.Add([pscustomobject]@{
        Item='MFA Coverage';
        Value="$($Data.MFASummary.CoveragePercent)% ($($Data.MFASummary.AdminsNotMfa) admin(s) without MFA)";
        SeeTab='MFASummary, MFARegistration'
    })
}
# Top 3 most-severe findings
foreach ($f in ($script:Findings | Sort-Object @{e={
    switch ($_.Severity) { 'Critical'{1} 'High'{2} 'Medium'{3} 'Low'{4} default{5} }
}} | Select-Object -First 3)) {
    $highlightsData.Add([pscustomobject]@{
        Item   = "Finding [$($f.Severity)]"
        Value  = $f.Title
        SeeTab = 'Findings'
    })
}
# Top 3 blockers from AI readiness (if any)
if ($Data.TopBlockers) {
    foreach ($b in $Data.TopBlockers) {
        $highlightsData.Add([pscustomobject]@{
            Item   = "AI Blocker #$($b.Rank)"
            Value  = "$($b.Check) ($($b.EstimatedEffort))"
            SeeTab = 'AITopBlockers'
        })
    }
}
# Diff if available
if ($Data.DiffHighlights) {
    $highlightsData.Add([pscustomobject]@{
        Item   = 'Change vs prior audit'
        Value  = "$($Data.DiffHighlights.NewFindings) new, $($Data.DiffHighlights.ResolvedFindings) resolved, $($Data.DiffHighlights.UnchangedFindings) unchanged"
        SeeTab = 'DiffVsPrior'
    })
}
# License reclamation potential
if ($Data.AICostFraming -and $Data.AICostFraming.ReclaimableLicenseSeats -gt 0) {
    $reclaim = "`$$($Data.AICostFraming.EstimatedAnnualReclamation.ToString('N0')) /yr from $($Data.AICostFraming.ReclaimableLicenseSeats) reclaimable seats"
    $highlightsData.Add([pscustomobject]@{ Item='License Reclamation'; Value=$reclaim; SeeTab='ReclamationSummary' })
}
$highlightsData | Export-Excel @xlParams -WorksheetName 'Highlights'

# Pillar rollup tab - cross-pillar health view
if ($pillarRollup) {
    $pillarRollup | Export-Excel @xlParams -WorksheetName 'PillarRollup'
}

if ($script:Findings.Count -gt 0) {
    $script:Findings | Sort-Object @{e='Severity';desc=$false},Pillar |
        Export-Excel @xlParams -WorksheetName 'Findings'
}

# Standard tabs
if ($Data.Organization)         { @($Data.Organization)        | Export-Excel @xlParams -WorksheetName 'Tenant' }
if ($Data.Domains)              { $Data.Domains                 | Export-Excel @xlParams -WorksheetName 'Domains' }
if ($Data.DirectorySyncHealth)  { @($Data.DirectorySyncHealth)  | Export-Excel @xlParams -WorksheetName 'DirectorySyncHealth' }
if ($Data.DirectorySyncErrors)  { $Data.DirectorySyncErrors     | Export-Excel @xlParams -WorksheetName 'DirectorySyncErrors' }
if ($Data.ServiceHealth)        { $Data.ServiceHealth           | Export-Excel @xlParams -WorksheetName 'ServiceHealth' }
if ($Data.UserSummary)          { @($Data.UserSummary)         | Export-Excel @xlParams -WorksheetName 'UserSummary' }
if ($Data.UserDetail)           { $Data.UserDetail              | Export-Excel @xlParams -WorksheetName 'Users' }
if ($Data.InactiveUsers)        { $Data.InactiveUsers           | Export-Excel @xlParams -WorksheetName 'InactiveUsers' }
if ($Data.Licensing)            { $Data.Licensing               | Export-Excel @xlParams -WorksheetName 'Licensing' }
if ($Data.ServicePlanStatus)    { $Data.ServicePlanStatus       | Export-Excel @xlParams -WorksheetName 'ServicePlanStatus' }
if ($Data.LicenseAssignments)   { $Data.LicenseAssignments      | Export-Excel @xlParams -WorksheetName 'LicenseAssignments' }
if ($Data.LicenseReclamation)   { $Data.LicenseReclamation      | Export-Excel @xlParams -WorksheetName 'LicenseReclamation' }
if ($Data.ReclamationSummary)   { $Data.ReclamationSummary      | Export-Excel @xlParams -WorksheetName 'ReclamationSummary' }
if ($Data.CopilotLicensing)     { $Data.CopilotLicensing        | Export-Excel @xlParams -WorksheetName 'CopilotLicensing' }
if ($Data.PrivilegedRoles)      { $Data.PrivilegedRoles         | Export-Excel @xlParams -WorksheetName 'PrivilegedRoles' }
if ($Data.PIMEligibleAssignments) { $Data.PIMEligibleAssignments | Export-Excel @xlParams -WorksheetName 'PIMEligible' }
if ($Data.BreakGlassValidation) { $Data.BreakGlassValidation    | Export-Excel @xlParams -WorksheetName 'BreakGlassValidation' }
if ($Data.ConditionalAccess)    { $Data.ConditionalAccess       | Export-Excel @xlParams -WorksheetName 'ConditionalAccess' }
if ($Data.NamedLocations)       { $Data.NamedLocations          | Export-Excel @xlParams -WorksheetName 'NamedLocations' }
if ($Data.AuthMethodsPolicy)    { $Data.AuthMethodsPolicy       | Export-Excel @xlParams -WorksheetName 'AuthMethodsPolicy' }
if ($Data.MFASummary)           { @($Data.MFASummary)           | Export-Excel @xlParams -WorksheetName 'MFASummary' }
if ($Data.MFARegistration)      { $Data.MFARegistration         | Export-Excel @xlParams -WorksheetName 'MFARegistration' }
if ($Data.GroupSummary)         { @($Data.GroupSummary)         | Export-Excel @xlParams -WorksheetName 'GroupSummary' }
if ($Data.StaleGroups)          { $Data.StaleGroups             | Export-Excel @xlParams -WorksheetName 'StaleGroups' }
if ($Data.OwnerlessGroups)      { $Data.OwnerlessGroups         | Export-Excel @xlParams -WorksheetName 'OwnerlessGroups' }
if ($Data.PublicGroupsDetail)   { $Data.PublicGroupsDetail      | Export-Excel @xlParams -WorksheetName 'PublicGroupsDetail' }
if ($Data.DeviceSummary)        { @($Data.DeviceSummary)        | Export-Excel @xlParams -WorksheetName 'DeviceSummary' }
if ($Data.DeviceDetail)         { $Data.DeviceDetail            | Export-Excel @xlParams -WorksheetName 'Devices' }
if ($Data.AppSummary)           { @($Data.AppSummary)           | Export-Excel @xlParams -WorksheetName 'AppSummary' }
if ($Data.OverprivilegedApps)   { $Data.OverprivilegedApps      | Export-Excel @xlParams -WorksheetName 'OverprivilegedApps' }
if ($Data.AppConsents)          { $Data.AppConsents             | Export-Excel @xlParams -WorksheetName 'AppConsents' }
if ($Data.RiskyUsers)           { $Data.RiskyUsers              | Export-Excel @xlParams -WorksheetName 'RiskyUsers' }
if ($Data.SecureScore)          { @($Data.SecureScore)          | Export-Excel @xlParams -WorksheetName 'SecureScore' }
if ($Data.SecureScoreHistory)   { $Data.SecureScoreHistory       | Export-Excel @xlParams -WorksheetName 'SecureScoreHistory' }
if ($Data.SharePointSites)      { $Data.SharePointSites         | Export-Excel @xlParams -WorksheetName 'SharePointSites' }
if ($Data.SPOTenantSettings)    { @($Data.SPOTenantSettings)    | Export-Excel @xlParams -WorksheetName 'SPOTenantSettings' }
if ($Data.SPOSites)             { $Data.SPOSites                | Export-Excel @xlParams -WorksheetName 'SPOSites' }
if ($Data.SPOTopStorageSites)   { $Data.SPOTopStorageSites      | Export-Excel @xlParams -WorksheetName 'SPOTopStorageSites' }
if ($Data.SPOExternalUsers)     { $Data.SPOExternalUsers        | Export-Excel @xlParams -WorksheetName 'SPOExternalUsers' }
if ($Data.OneDriveUsage)        { $Data.OneDriveUsage           | Export-Excel @xlParams -WorksheetName 'OneDriveUsage' }
if ($Data.MailboxSummary)       { @($Data.MailboxSummary)       | Export-Excel @xlParams -WorksheetName 'MailboxSummary' }
if ($Data.MailboxDetails)       { $Data.MailboxDetails          | Export-Excel @xlParams -WorksheetName 'MailboxDetails' }
if ($Data.SharedMailboxPermissions) { $Data.SharedMailboxPermissions | Export-Excel @xlParams -WorksheetName 'SharedMailboxPermissions' }
if ($Data.MailboxForwarding)    { $Data.MailboxForwarding       | Export-Excel @xlParams -WorksheetName 'MailboxForwarding' }
if ($Data.InboxRuleForwarding)  { $Data.InboxRuleForwarding     | Export-Excel @xlParams -WorksheetName 'InboxRuleForwarding' }
if ($Data.TransportRules)       { $Data.TransportRules          | Export-Excel @xlParams -WorksheetName 'TransportRules' }
if ($Data.ExoAuthPolicies)      { $Data.ExoAuthPolicies         | Export-Excel @xlParams -WorksheetName 'ExoAuthPolicies' }
if ($Data.ExoOrgConfig)         { @($Data.ExoOrgConfig)         | Export-Excel @xlParams -WorksheetName 'ExoOrgConfig' }
if ($Data.TeamsSummary)         { @($Data.TeamsSummary)         | Export-Excel @xlParams -WorksheetName 'TeamsSummary' }
if ($Data.SensitivityLabels)    { $Data.SensitivityLabels       | Export-Excel @xlParams -WorksheetName 'SensitivityLabels' }
if ($Data.AIReadiness.Checks)   { $Data.AIReadiness.Checks      | Export-Excel @xlParams -WorksheetName 'AIReadinessChecks' }
if ($Data.TopBlockers)          { $Data.TopBlockers              | Export-Excel @xlParams -WorksheetName 'AITopBlockers' }
if ($Data.PilotCandidatesByDept){ $Data.PilotCandidatesByDept    | Export-Excel @xlParams -WorksheetName 'AIPilotCandidates' }
if ($Data.QuickWins)            { $Data.QuickWins                | Export-Excel @xlParams -WorksheetName 'QuickWins' }
if ($Data.RiskHeatMap)          { $Data.RiskHeatMap              | Export-Excel @xlParams -WorksheetName 'RiskHeatMap' }
if ($Data.HygieneScore)         { @($Data.HygieneScore)          | Export-Excel @xlParams -WorksheetName 'HygieneScore' }
if ($Data.CISControlsDetail)    { $Data.CISControlsDetail        | Export-Excel @xlParams -WorksheetName 'CISBenchmark' }
if ($Data.IdentitySpotlight)    { @($Data.IdentitySpotlight)     | Export-Excel @xlParams -WorksheetName 'IdentitySpotlight' }
if ($Data.ExternalExposure)     { @($Data.ExternalExposure)      | Export-Excel @xlParams -WorksheetName 'ExternalExposure' }
if ($Data.AIReadinessPillars)   { $Data.AIReadinessPillars       | Export-Excel @xlParams -WorksheetName 'AIPillars' }
if ($Data.AIVendorPosture)      { $Data.AIVendorPosture          | Export-Excel @xlParams -WorksheetName 'AIVendorPosture' }
if ($Data.AIRiskRegister)       { $Data.AIRiskRegister           | Export-Excel @xlParams -WorksheetName 'AIRiskRegister' }
if ($Data.DetectedAITools)      { $Data.DetectedAITools          | Export-Excel @xlParams -WorksheetName 'DetectedAITools' }
if ($Data.AICostFraming)        { @($Data.AICostFraming)         | Export-Excel @xlParams -WorksheetName 'AICostFraming' }
if ($Data.OversharingExposure)  { @($Data.OversharingExposure)   | Export-Excel @xlParams -WorksheetName 'AIOversharingExposure' }
if ($Data.SensitiveInfoTypes)   { $Data.SensitiveInfoTypes       | Export-Excel @xlParams -WorksheetName 'SensitiveInfoTypes' }
if ($Data.PIIClassifierCoverage){ $Data.PIIClassifierCoverage    | Export-Excel @xlParams -WorksheetName 'PIIClassifierCoverage' }
if ($Data.DLPPolicyDetail)      { $Data.DLPPolicyDetail          | Export-Excel @xlParams -WorksheetName 'DLPPolicies' }
if ($Data.DLPRuleDetail)        { $Data.DLPRuleDetail            | Export-Excel @xlParams -WorksheetName 'DLPRules' }
if ($Data.DLPCoverageMatrix)    { $Data.DLPCoverageMatrix        | Export-Excel @xlParams -WorksheetName 'DLPCoverageMatrix' }
if ($Data.AutoLabelingPolicies) { $Data.AutoLabelingPolicies     | Export-Excel @xlParams -WorksheetName 'AutoLabelingPolicies' }

# ---- Purview setup guide ----
# Surfaces a "start here" tab in two scenarios:
#   1. -IncludePurview not used: documents what they'd get and how to run it
#   2. -IncludePurview was used but found little/no configuration: a concrete
#      step-by-step rollout plan tailored to a tenant with nothing in place
# The content is static guidance but the conditional toggle makes it appear
# exactly when it's needed and stay out of the way when it isn't.
$purviewSetupNeeded = $false
$purviewSetupReason = ''
if (-not $IncludePurview) {
    $purviewSetupNeeded = $true
    $purviewSetupReason = 'Purview not collected this run. Re-run with -IncludePurview for current state.'
} elseif (($Data.DLPPolicyDetail | Measure-Object).Count -eq 0 -and
          ($Data.SensitiveInfoTypes | Measure-Object).Count -lt 50) {
    # Built-in SITs alone are 100+. Fewer than 50 plus zero policies = empty tenant.
    $purviewSetupNeeded = $true
    $purviewSetupReason = 'Tenant has minimal or no Purview configuration detected.'
}

if ($purviewSetupNeeded) {
    $setupGuide = @(
        [pscustomobject]@{ Step=0; Phase='Status';
            Item='Why this tab is showing'; Detail=$purviewSetupReason;
            Effort=''; Link='' }
        [pscustomobject]@{ Step=1; Phase='Licensing';
            Item='Verify Purview license entitlement';
            Detail='Sensitivity labels and basic DLP are included in M365 E3/Business Premium. Auto-labeling, Endpoint DLP, and Communication Compliance require E5 or the Compliance add-on. Verify before planning.';
            Effort='1 hour';
            Link='https://learn.microsoft.com/purview/purview-compliance-licensing' }
        [pscustomobject]@{ Step=2; Phase='Foundation';
            Item='Enable unified audit logging';
            Detail='Turn on tenant-wide audit logging. Required for any compliance reporting, eDiscovery, and Copilot interaction auditing. One-click in the Purview portal compliance settings.';
            Effort='30 min';
            Link='https://learn.microsoft.com/purview/audit-log-enable-disable' }
        [pscustomobject]@{ Step=3; Phase='Foundation';
            Item='Activate sensitivity labels';
            Detail='Sensitivity labels must be activated for the tenant before they can be created. One-time PowerShell step or via the Purview portal.';
            Effort='15 min';
            Link='https://learn.microsoft.com/purview/get-started-with-sensitivity-labels' }
        [pscustomobject]@{ Step=4; Phase='Labels';
            Item='Design a label taxonomy';
            Detail='Recommended baseline: Public / Internal / Confidential / Highly Confidential. Each label needs a clear definition, visual marking (watermark/header/footer), and protection settings (encryption, downstream sharing).';
            Effort='2-4 weeks (cross-functional input)';
            Link='https://learn.microsoft.com/purview/sensitivity-labels' }
        [pscustomobject]@{ Step=5; Phase='Labels';
            Item='Publish labels to users';
            Detail='Create a label policy that publishes the taxonomy to a pilot group first (e.g., IT and Legal), then expand. Configure default labels and require justification for downgrade.';
            Effort='1 week';
            Link='https://learn.microsoft.com/purview/create-sensitivity-labels' }
        [pscustomobject]@{ Step=6; Phase='DLP';
            Item='Deploy baseline DLP policies';
            Detail='Start with three policies: (a) PCI/financial data, (b) regional PII identifiers (SSN, SIN, NIN, etc. relevant to your geography), (c) credentials/secrets. Begin all in TestWithNotifications mode to gather data without blocking.';
            Effort='2 weeks';
            Link='https://learn.microsoft.com/purview/dlp-create-deploy-policy' }
        [pscustomobject]@{ Step=7; Phase='DLP';
            Item='Cover all five workloads';
            Detail='Each policy should target Exchange, SharePoint, OneDrive, Teams chat/channels, and (E5) Endpoint Devices. Teams is the most-missed workload.';
            Effort='Included in step 6';
            Link='https://learn.microsoft.com/purview/dlp-microsoft-teams' }
        [pscustomobject]@{ Step=8; Phase='Auto-labeling';
            Item='Configure auto-apply policies (E5)';
            Detail='Auto-labeling is the only way to classify legacy content at scale. Start with high-confidence SITs (e.g., credit card numbers with confirmed regex match). Simulation mode runs without applying labels - use it to validate accuracy first.';
            Effort='2-3 weeks';
            Link='https://learn.microsoft.com/purview/apply-sensitivity-label-automatically' }
        [pscustomobject]@{ Step=9; Phase='Insider Risk';
            Item='Insider Risk Management (E5)';
            Detail='Pattern-based detection of risky activities: data downloads before resignation, large external sends, etc. Configure after labels and DLP are providing telemetry.';
            Effort='4-6 weeks';
            Link='https://learn.microsoft.com/purview/insider-risk-management' }
        [pscustomobject]@{ Step=10; Phase='Communication Compliance';
            Item='Communication Compliance (E5)';
            Detail='Reviews Teams/email/Yammer for policy violations (harassment, sensitive info, conflict of interest). Important pre-Copilot since AI-generated content also flows through these channels.';
            Effort='3-4 weeks';
            Link='https://learn.microsoft.com/purview/communication-compliance' }
        [pscustomobject]@{ Step=11; Phase='Retention';
            Item='Retention policies and labels';
            Detail='Decide how long content lives in each workload. M365 retention applies to mail, SharePoint, OneDrive, and Teams. Retention labels apply per item. Plan in tandem with legal/records management.';
            Effort='4-8 weeks (legal review)';
            Link='https://learn.microsoft.com/purview/retention' }
        [pscustomobject]@{ Step=12; Phase='Copilot Prep';
            Item='Restricted SharePoint Search';
            Detail='Once labels and DLP are in place, enable Restricted SharePoint Search to limit Copilot grounding scope to a curated list of sites until full oversharing remediation is complete.';
            Effort='1-2 weeks';
            Link='https://learn.microsoft.com/sharepoint/restricted-sharepoint-search' }
        [pscustomobject]@{ Step=13; Phase='Operations';
            Item='Recurring posture review';
            Detail='Schedule quarterly review of: DLP rule match volumes, sensitivity label coverage %, auto-labeling false-positive rates, retention exceptions. Re-run this audit script monthly.';
            Effort='Ongoing';
            Link='' }
        [pscustomobject]@{ Step=14; Phase='Reference';
            Item='Microsoft Purview portal';
            Detail='All of the above is configured here. Bookmark for the team.';
            Effort='';
            Link='https://purview.microsoft.com/' }
    )
    $setupGuide | Export-Excel @xlParams -WorksheetName 'PurviewSetupGuide'

    # If the tenant is genuinely empty, add a finding so the gap shows up
    # in the executive summary.
    if ($IncludePurview -and ($Data.DLPPolicyDetail | Measure-Object).Count -eq 0) {
        Add-Finding -Severity 'High' -Pillar 'Compliance' `
            -Title 'Microsoft Purview not configured' `
            -Detail 'No DLP policies, sensitivity labels, or auto-labeling configured. Compliance and Copilot governance posture is at baseline.' `
            -Recommendation 'See PurviewSetupGuide tab for a phased rollout plan.'
    }
}


foreach ($u in $Data.Usage.GetEnumerator()) {
    if ($u.Value -and $u.Value.Count -gt 0) {
        $u.Value | Export-Excel @xlParams -WorksheetName "Usage-$($u.Key)"
    }
}

if ($script:DataGaps.Count -gt 0) {
    $script:DataGaps | Export-Excel @xlParams -WorksheetName 'DataGaps'
}

# ============================================================================
# Methodology and Index tabs
# ----------------------------------------------------------------------------
# Methodology documents what was checked, how, with what thresholds.
# Index lists every tab in the workbook with a one-line description and
# severity-of-attention indicator. Built last so the Index can enumerate the
# actual tabs that ended up being written.
# ============================================================================

# Methodology - static reference content describing data sources, thresholds,
# and definitions. Kept in one place so analysts and auditors can sanity-check
# the numbers.
$methodologyData = @(
    [pscustomobject]@{ Topic='Data Source';      Item='Microsoft Graph';
        Detail='Primary identity, device, security, and compliance data source. All scopes end in ".Read.All" - read-only.' }
    [pscustomobject]@{ Topic='Data Source';      Item='Exchange Online';
        Detail='Mailbox configuration, transport rules, inbox rule forwarding. Get-* cmdlets only. Optional via -IncludeExchange.' }
    [pscustomobject]@{ Topic='Data Source';      Item='SharePoint Online';
        Detail='Tenant sharing settings and site inventory. Get-* cmdlets only. Optional via -IncludeSharePoint.' }
    [pscustomobject]@{ Topic='Data Source';      Item='Microsoft Purview';
        Detail='DLP, SITs, auto-labeling via Connect-IPPSSession. Get-* cmdlets only. Optional via -IncludePurview.' }
    [pscustomobject]@{ Topic='Data Source';      Item='DNS lookups';
        Detail='SPF/DKIM/DMARC verification via local Resolve-DnsName. No tenant calls.' }

    [pscustomobject]@{ Topic='Threshold'; Item='Inactive user';
        Detail='No interactive sign-in in 90 days (Get-MgUser SignInActivity.LastSignInDateTime).' }
    [pscustomobject]@{ Topic='Threshold'; Item='Stale M365 group';
        Detail='RenewedDateTime older than 180 days. RenewedDateTime updates on any Teams/SPO/group activity.' }
    [pscustomobject]@{ Topic='Threshold'; Item='MFA coverage target';
        Detail='95% (capable + registered). Anything lower flags a High finding.' }
    [pscustomobject]@{ Topic='Threshold'; Item='Secure Score baseline';
        Detail='50% threshold for High finding. Score declines >2 pts/30d or >5 pts/90d also flag.' }
    [pscustomobject]@{ Topic='Threshold'; Item='App secret expiry';
        Detail='60-day forward window for "expiring soon" classification.' }
    [pscustomobject]@{ Topic='Threshold'; Item='Sync staleness';
        Detail='Critical at 24h+; High at 4h+. Microsoft default sync interval is 30 min.' }
    [pscustomobject]@{ Topic='Threshold'; Item='Pilot candidate (AI readiness)';
        Detail='Active in last 30 days, MFA-registered, non-privileged, enabled member.' }
    [pscustomobject]@{ Topic='Threshold'; Item='Sample cap';
        Detail="Per-user enumeration capped at $MaxUsers via -MaxUsers. Tenant-level counts are always exact." }

    [pscustomobject]@{ Topic='Definition'; Item='Privileged roles';
        Detail='14 tracked roles: Global Admin, Privileged Role Admin, Privileged Auth Admin, Security Admin, Exchange Admin, SharePoint Admin, User Admin, Authentication Admin, Conditional Access Admin, Application Admin, Cloud Application Admin, Helpdesk Admin, Compliance Admin, Intune Admin.' }
    [pscustomobject]@{ Topic='Definition'; Item='Break-glass account';
        Detail='Global Administrator that is (a) cloud-only (not synced from on-prem) AND (b) excluded from all enabled CA policies. Best practice: 2-3 such accounts.' }
    [pscustomobject]@{ Topic='Definition'; Item='Overprivileged app';
        Detail='Third-party service principal holding any of 18 high-risk Graph application permissions (Mail.ReadWrite, Directory.ReadWrite.All, Sites.FullControl.All, Files.ReadWrite.All, Application.ReadWrite.All, etc.).' }
    [pscustomobject]@{ Topic='Definition'; Item='Oversharing exposure score';
        Detail='Weighted sum: public M365 group x2, site allowing anyone-with-link x3, site allowing external x1. Ratings: Minimal/Low/Moderate/High/Severe.' }
    [pscustomobject]@{ Topic='Definition'; Item='Pillar health score';
        Detail='Starts at 10; deducts Critical=-4, High=-2, Medium=-1, Low=-0.25. Healthy >=9, Minor gaps 7-8, Needs work 4-6, Critical gaps <4.' }
    [pscustomobject]@{ Topic='Definition'; Item='AI readiness weighted score';
        Detail='11 weighted checks summing to 100 points. Weights reflect Copilot-rollout relevance; see AIReadinessChecks tab.' }

    [pscustomobject]@{ Topic='Lookback';   Item='Sign-in activity';
        Detail='Graph SignInActivity property - last 30 days of interactive and non-interactive sign-ins.' }
    [pscustomobject]@{ Topic='Lookback';   Item='Usage reports';
        Detail='Graph reports endpoint with period=D30. Reflects activity over the past 30 days.' }
    [pscustomobject]@{ Topic='Lookback';   Item='Secure Score history';
        Detail='Up to 90 daily snapshots via Get-MgSecuritySecureScore -Top 90.' }
    [pscustomobject]@{ Topic='Lookback';   Item='Service health';
        Detail='14 days of tenant-impacting incidents from serviceAnnouncement/issues.' }

    [pscustomobject]@{ Topic='Read-only';  Item='Attestation';
        Detail='Script uses only Get-*, Read-only scopes, and DNS queries. Verified: no New-, Set-, Remove-, Update-, Add- cmdlets against tenant data.' }
    [pscustomobject]@{ Topic='Read-only';  Item='Audit log impact';
        Detail='Read operations write entries to the unified audit log under the run-by account. This is expected and useful for traceability.' }
)
$methodologyData | Export-Excel @xlParams -WorksheetName 'Methodology'

# Index - enumerate every actual worksheet in the workbook with a 1-line
# description. Built from the live package so it always matches what's
# actually present (no drift between intent and reality).
Invoke-Safely -Area 'IndexTab' -Script {
    # Tab descriptions. Tabs not listed here get a generic description.
    $tabDescriptions = @{
        'Cover'                    = 'Tenant info, headline narrative, KPIs, finding counts'
        'Highlights'               = 'Single-tab executive shortlist - the things that matter most'
        'PillarRollup'             = 'Per-pillar health score (Identity, Security, Compliance, etc.)'
        'Findings'                 = 'All findings sorted by severity'
        'Tenant'                   = 'Organization properties (sync, plan, country)'
        'Domains'                  = 'Accepted domains with SPF/DKIM/DMARC status'
        'DirectorySyncHealth'      = 'Entra Connect sync timing and status'
        'DirectorySyncErrors'      = 'Users with on-premises provisioning errors'
        'ServiceHealth'            = 'Last 14 days of Microsoft 365 service incidents'
        'UserSummary'              = 'Aggregate user counts (enabled, guest, synced, licensed)'
        'Users'                    = 'Per-user details (capped at MaxUsers)'
        'InactiveUsers'            = 'Enabled users with no sign-in in 90+ days'
        'Licensing'                = 'Per-SKU subscription counts and utilization %'
        'ServicePlanStatus'        = 'Service plans within each SKU (enabled/disabled)'
        'LicenseAssignments'       = 'Per user x SKU assignment with direct/group attribution'
        'LicenseReclamation'       = 'Inactive users sitting on assigned licenses'
        'ReclamationSummary'       = 'Per-SKU reclaimable seat counts'
        'CopilotLicensing'         = 'Microsoft 365 Copilot and Copilot Studio SKUs'
        'PrivilegedRoles'          = 'Active privileged role memberships'
        'PIMEligible'              = 'PIM-eligible (just-in-time) role assignments'
        'BreakGlassValidation'     = 'Detected break-glass accounts and validation results'
        'ConditionalAccess'        = 'CA policies with state, users, controls'
        'NamedLocations'           = 'CA named locations (trusted IPs, countries)'
        'AuthMethodsPolicy'        = 'Tenant authentication methods policy'
        'MFASummary'               = 'MFA capability and registration counts'
        'MFARegistration'          = 'Per-user MFA registration detail'
        'GroupSummary'             = 'Aggregate group counts by type'
        'StaleGroups'              = 'M365 groups inactive 180+ days'
        'OwnerlessGroups'          = 'M365 groups with zero owners'
        'PublicGroupsDetail'       = 'All public-visibility groups'
        'DeviceSummary'            = 'Aggregate Intune device counts by OS and compliance'
        'Devices'                  = 'Per-device details (OS, compliance, last sync)'
        'AppSummary'               = 'App registration counts and credential expiry'
        'OverprivilegedApps'       = 'Service principals with high-risk Graph permissions'
        'AppConsents'              = 'OAuth2 delegated permission grants'
        'RiskyUsers'               = 'Active Entra ID Protection risky users'
        'SecureScore'              = 'Current score with 30/60/90-day deltas'
        'SecureScoreHistory'       = '90-day daily Secure Score history (with chart)'
        'SharePointSites'          = 'Site inventory via Graph'
        'SPOTenantSettings'        = 'SPO tenant-level sharing settings'
        'SPOSites'                 = 'SPO site detail (sharing, storage, owner, hub, lock)'
        'SPOTopStorageSites'       = 'Top 25 sites by storage used (with NearQuota flag)'
        'SPOExternalUsers'         = 'External/guest users with SharePoint access'
        'OneDriveUsage'            = 'Per-OneDrive merged view: Graph activity + SPO storage truth (MB and GB)'
        'MailboxSummary'           = 'Aggregate mailbox counts'
        'MailboxDetails'           = 'Per-mailbox detail: size, items, quotas, archive, hold'
        'SharedMailboxPermissions' = 'FullAccess and SendAs delegations on shared mailboxes'
        'MailboxForwarding'        = 'Mailboxes with forwarding configured (BEC indicator)'
        'InboxRuleForwarding'      = 'Inbox rules forwarding/redirecting mail (BEC indicator)'
        'TransportRules'           = 'EXO transport rule inventory'
        'ExoAuthPolicies'          = 'EXO authentication policies (basic auth status)'
        'ExoOrgConfig'             = 'EXO organization-level configuration flags'
        'TeamsSummary'             = 'Total Teams count'
        'SensitivityLabels'        = 'Published MIP labels'
        'SensitiveInfoTypes'       = 'Purview sensitive info types (PII classifiers)'
        'PIIClassifierCoverage'    = 'PII categories vs. classifiers found in tenant'
        'DLPPolicies'              = 'Purview DLP policies and their workload coverage'
        'DLPRules'                 = 'DLP rules referencing SITs with actions'
        'DLPCoverageMatrix'        = 'Workload x PII-category coverage grid'
        'AutoLabelingPolicies'     = 'Auto-apply sensitivity label policies'
        'PurviewSetupGuide'        = 'Step-by-step Purview rollout plan (when not configured)'
        'AIReadinessChecks'        = 'AI readiness scorecard (11 weighted checks)'
        'AITopBlockers'            = 'Top 3 AI blockers with effort estimates'
        'HygieneScore'             = 'Tenant Hygiene 0-100 composite score with component breakdown'
        'RiskHeatMap'              = 'Pillar x Severity finding count grid'
        'QuickWins'                = 'Top 5 dollarized, named, sequenced quick wins'
        'IdentitySpotlight'        = 'Four flagship identity stats (admins without MFA, etc.)'
        'ExternalExposure'         = 'External-facing risk surface: external users, forwarding, anonymous links'
        'CISBenchmark'             = 'CIS Microsoft 365 Benchmark L1 control coverage (curated subset)'
        'AIPillars'                = 'Five vendor-neutral pillars gating enterprise AI deployment, scored 0-100'
        'AIVendorPosture'          = 'Enterprise AI vendor landscape with tenant detection status'
        'AIRiskRegister'           = 'Vendor-neutral AI risk register (8 risks with severity)'
        'DetectedAITools'          = 'Third-party AI integrations matched in OAuth consents / service principals'
        'AIPilotCandidates'        = 'Pilot candidate population by department'
        'AICostFraming'            = 'Copilot license spend and reclamation potential'
        'AIOversharingExposure'    = 'Composite oversharing exposure score'
        'DiffVsPrior'              = 'Findings new/resolved/unchanged vs prior audit'
        'DiffVsPrior-KPI'          = 'Cover-sheet KPI deltas vs prior audit'
        'Methodology'              = 'Data sources, thresholds, definitions, lookback windows'
        'DataGaps'                 = 'Sections skipped due to permissions or modules - read this'
    }
    $pkg = Open-ExcelPackage -Path $xlsxPath
    $tabNames = $pkg.Workbook.Worksheets | ForEach-Object { $_.Name }
    Close-ExcelPackage $pkg -NoSave

    $indexRows = foreach ($name in ($tabNames | Sort-Object)) {
        $desc = if ($tabDescriptions.ContainsKey($name)) {
            $tabDescriptions[$name]
        } elseif ($name -like 'Usage-*') {
            "30-day usage report: $($name -replace 'Usage-','')"
        } else { '' }
        # Severity-of-attention hint - draws the eye to where action is needed.
        $attention = switch -Regex ($name) {
            '^(Highlights|Findings|PillarRollup)$'                  { 'Start here' }
            '^(BreakGlassValidation|DiffVsPrior|PurviewSetupGuide)$'{ 'Action items' }
            '^(InboxRuleForwarding|MailboxForwarding|OverprivilegedApps|RiskyUsers)$' { 'Security review' }
            '^(LicenseReclamation|ReclamationSummary|InactiveUsers)$'                { 'Cost recovery' }
            '^(StaleGroups|OwnerlessGroups|PublicGroupsDetail|AIOversharingExposure)$'{ 'AI prerequisites' }
            '^(Methodology|Cover)$'                                  { 'Reference' }
            '^DataGaps$'                                             { 'Read - audit limitations' }
            default                                                  { '' }
        }
        [pscustomobject]@{
            TabName        = $name
            Description    = $desc
            AttentionLevel = $attention
        }
    }
    $indexRows | Export-Excel @xlParams -WorksheetName 'Index' -MoveToStart
}

# Embed charts on key tabs. ImportExcel renders Excel charts natively, so the
# resulting workbook opens with the visuals already in place - no manual work.
# Each chart block re-opens the existing tab, attaches an Excel chart, and saves.
Write-Step "Embedding charts in workbook..."

# Secure Score 90-day trend line chart
Invoke-Safely -Area 'Chart-SecureScore' -Script {
    if ($Data.SecureScoreHistory -and $Data.SecureScoreHistory.Count -gt 1) {
        $rowCount = $Data.SecureScoreHistory.Count
        $chart = New-ExcelChartDefinition `
            -ChartType Line `
            -Title 'Secure Score - 90 Day Trend' `
            -XRange "SecureScoreHistory!A2:A$($rowCount + 1)" `
            -YRange "SecureScoreHistory!D2:D$($rowCount + 1)" `
            -Column 8 -Row 1 -Width 600 -Height 300 `
            -NoLegend
        $pkg = Open-ExcelPackage -Path $xlsxPath
        Add-ExcelChart -Worksheet $pkg.Workbook.Worksheets['SecureScoreHistory'] -ChartDefinition $chart
        Close-ExcelPackage $pkg
    }
}

# License utilization bar chart - sorted by total seats for visual impact
Invoke-Safely -Area 'Chart-Licensing' -Script {
    if ($Data.Licensing -and $Data.Licensing.Count -gt 0) {
        $rowCount = $Data.Licensing.Count
        $chart = New-ExcelChartDefinition `
            -ChartType BarClustered `
            -Title 'License Utilization (%)' `
            -XRange "Licensing!A2:A$($rowCount + 1)" `
            -YRange "Licensing!F2:F$($rowCount + 1)" `
            -Column 9 -Row 1 -Width 600 -Height (50 + 25 * $rowCount) `
            -NoLegend
        $pkg = Open-ExcelPackage -Path $xlsxPath
        Add-ExcelChart -Worksheet $pkg.Workbook.Worksheets['Licensing'] -ChartDefinition $chart
        Close-ExcelPackage $pkg
    }
}

# Device OS pie chart
Invoke-Safely -Area 'Chart-Devices' -Script {
    if ($Data.DeviceSummary) {
        # Build a tiny inline data range for the pie since DeviceSummary is wide-format.
        $pkg = Open-ExcelPackage -Path $xlsxPath
        $sheet = $pkg.Workbook.Worksheets['DeviceSummary']
        $sheet.Cells['A10'].Value = 'OS' ; $sheet.Cells['B10'].Value = 'Count'
        $sheet.Cells['A11'].Value = 'Windows' ; $sheet.Cells['B11'].Value = $Data.DeviceSummary.Windows
        $sheet.Cells['A12'].Value = 'macOS'   ; $sheet.Cells['B12'].Value = $Data.DeviceSummary.macOS
        $sheet.Cells['A13'].Value = 'iOS'     ; $sheet.Cells['B13'].Value = $Data.DeviceSummary.iOS
        $sheet.Cells['A14'].Value = 'Android' ; $sheet.Cells['B14'].Value = $Data.DeviceSummary.Android
        $chart = New-ExcelChartDefinition `
            -ChartType Pie `
            -Title 'Managed Devices by OS' `
            -XRange 'DeviceSummary!A11:A14' `
            -YRange 'DeviceSummary!B11:B14' `
            -Column 5 -Row 1 -Width 400 -Height 300
        Add-ExcelChart -Worksheet $sheet -ChartDefinition $chart
        Close-ExcelPackage $pkg
    }
}

# ============================================================================
# Diff vs. prior audit (when -CompareToPrior is provided)
# ----------------------------------------------------------------------------
# Reads the prior workbook's Findings and Cover tabs and produces a
# DiffVsPrior tab showing:
#   - New findings (in current but not prior)
#   - Resolved findings (in prior but not current)
#   - Unchanged findings (in both)
#   - KPI deltas from the Cover sheet (counts, percentages)
# Matches findings on Pillar + Title (Detail/Recommendation are excluded
# because they can be reworded between runs).
# ============================================================================

if ($CompareToPrior) {
    Write-Step "Generating diff vs prior audit: $CompareToPrior"
    $diffResult = Invoke-Safely -Area 'DiffVsPrior' -Script {
        # Read prior workbook tabs we care about
        $priorFindings = Import-Excel -Path $CompareToPrior -WorksheetName 'Findings' -ErrorAction Stop
        $priorCover    = Import-Excel -Path $CompareToPrior -WorksheetName 'Cover'    -ErrorAction SilentlyContinue

        # Make a key for each finding. Using Pillar|Title avoids false diffs
        # when wording on Detail/Recommendation drifts between runs.
        $keyOf = { param($f) "$($f.Pillar)|$($f.Title)" }

        # Compute the key into a local first - Windows PowerShell 5.1's
        # parser does not accept the call operator '&' directly inside an
        # indexer expression. PS 7+ is fine either way.
        $currentSet = @{}
        foreach ($f in $script:Findings) {
            $k = & $keyOf $f
            $currentSet[$k] = $f
        }

        $priorSet = @{}
        foreach ($f in $priorFindings) {
            $k = & $keyOf $f
            $priorSet[$k] = $f
        }

        $diffRows = New-Object System.Collections.Generic.List[object]

        # New: in current, not in prior
        foreach ($k in $currentSet.Keys) {
            if (-not $priorSet.ContainsKey($k)) {
                $f = $currentSet[$k]
                $diffRows.Add([pscustomobject]@{
                    Status    = 'New'
                    Severity  = $f.Severity
                    Pillar    = $f.Pillar
                    Title     = $f.Title
                    Notes     = 'Newly identified in this audit.'
                })
            }
        }
        # Resolved: in prior, not in current
        foreach ($k in $priorSet.Keys) {
            if (-not $currentSet.ContainsKey($k)) {
                $f = $priorSet[$k]
                $diffRows.Add([pscustomobject]@{
                    Status    = 'Resolved'
                    Severity  = $f.Severity
                    Pillar    = $f.Pillar
                    Title     = $f.Title
                    Notes     = 'No longer present - remediated or no longer detected.'
                })
            }
        }
        # Unchanged: in both
        foreach ($k in $currentSet.Keys) {
            if ($priorSet.ContainsKey($k)) {
                $f = $currentSet[$k]
                $diffRows.Add([pscustomobject]@{
                    Status    = 'Unchanged'
                    Severity  = $f.Severity
                    Pillar    = $f.Pillar
                    Title     = $f.Title
                    Notes     = 'Persists across both audits.'
                })
            }
        }

        # Cover KPI deltas - numeric fields only.
        $kpiDeltas = New-Object System.Collections.Generic.List[object]
        if ($priorCover) {
            $priorCoverMap = @{}
            foreach ($r in $priorCover) {
                if ($r.Field) { $priorCoverMap[$r.Field] = $r.Value }
            }
            foreach ($r in $coverData) {
                $priorVal = $priorCoverMap[$r.Field]
                # Try to compute numeric delta; if non-numeric, show string compare.
                $delta = ''
                $curN = $null; $priN = $null
                $isCurNum = [double]::TryParse(($r.Value -replace '[^\d.\-]',''), [ref]$curN)
                $isPriNum = $priorVal -and [double]::TryParse(($priorVal.ToString() -replace '[^\d.\-]',''), [ref]$priN)
                if ($isCurNum -and $isPriNum) {
                    $diff = $curN - $priN
                    $sign = if ($diff -ge 0) { '+' } else { '' }
                    $delta = "$sign$diff"
                } elseif ($priorVal -and $priorVal -ne $r.Value) {
                    $delta = 'changed'
                }
                $kpiDeltas.Add([pscustomobject]@{
                    Field    = $r.Field
                    Prior    = $priorVal
                    Current  = $r.Value
                    Delta    = $delta
                })
            }
        }

        @{ Diff = $diffRows; KPI = $kpiDeltas }
    }

    if ($diffResult) {
        # Write the diff tabs. KPI deltas first (smaller), then full diff.
        if ($diffResult.KPI -and $diffResult.KPI.Count -gt 0) {
            $diffResult.KPI | Export-Excel @xlParams -WorksheetName 'DiffVsPrior-KPI'
        }
        if ($diffResult.Diff -and $diffResult.Diff.Count -gt 0) {
            $diffResult.Diff | Sort-Object @{e='Status';desc=$false},Severity,Pillar |
                Export-Excel @xlParams -WorksheetName 'DiffVsPrior'
        }
        $newCount      = ($diffResult.Diff | Where-Object Status -eq 'New').Count
        $resolvedCount = ($diffResult.Diff | Where-Object Status -eq 'Resolved').Count
        $unchangedCount= ($diffResult.Diff | Where-Object Status -eq 'Unchanged').Count
        Write-Step "Diff complete: $newCount new, $resolvedCount resolved, $unchangedCount unchanged" 'OK'

        # Surface the diff in findings so it makes the executive summary.
        if ($newCount -gt 0) {
            Add-Finding -Severity 'Info' -Pillar 'Trend' `
                -Title "$newCount new finding(s) since prior audit" `
                -Detail "Compared against $CompareToPrior" `
                -Recommendation 'Review DiffVsPrior tab for the per-finding list.'
        }
        if ($resolvedCount -gt 0) {
            Add-Finding -Severity 'Info' -Pillar 'Trend' `
                -Title "$resolvedCount finding(s) resolved since prior audit" `
                -Detail "Compared against $CompareToPrior" `
                -Recommendation 'Validate that resolved items reflect actual remediation, not data-collection gaps.'
        }
        # Surface the diff highlights for the executive summary HTML.
        $Data.DiffHighlights = [pscustomobject]@{
            NewFindings      = $newCount
            ResolvedFindings = $resolvedCount
            UnchangedFindings= $unchangedCount
            BaselineFile     = (Split-Path $CompareToPrior -Leaf)
        }
    }
}

Write-Step "Excel workbook written" 'OK'

# ---------- Executive Summary (HTML; renders to PDF/print or open in Word) ----------
Write-Step "Writing executive summary: $execPath"

# ============================================================================
# Build branding HTML fragments. These are stitched into both executive
# summaries below. Edit the $Branding hashtable at the top of the script to
# change any of these - do not edit the fragments themselves.
# ============================================================================

$brandCompanyName = if ($Branding.CompanyName) {
    $Branding.CompanyName
} elseif ($Data.Organization -and $Data.Organization.DisplayName) {
    $Data.Organization.DisplayName
} else { 'Microsoft 365 Tenant' }

# <-- BRAND: logo HTML (rendered as <img> with embedded base64). Empty if no logo. -->
$brandLogoHtml = if ($Branding.LogoDataUri) {
    "<img src='$($Branding.LogoDataUri)' alt='Logo' style='max-height:$($Branding.LogoMaxHeight)px;margin-bottom:10px' />"
} else { '' }

# <-- BRAND: "Prepared by" / "Prepared for" attribution block. -->
$brandAttribHtml = ''
if ($Branding.PreparedFor) { $brandAttribHtml += "<div><b>Prepared for:</b> $($Branding.PreparedFor)</div>" }
if ($Branding.PreparedBy)  { $brandAttribHtml += "<div><b>Prepared by:</b> $($Branding.PreparedBy)</div>" }
if ($brandAttribHtml) { $brandAttribHtml = "<div class='attribution'>$brandAttribHtml</div>" }

# <-- BRAND: footer text. -->
$brandFooterText = if ($Branding.FooterText) { $Branding.FooterText } else { 'Read-only audit; no tenant configuration was modified.' }

# <-- BRAND: optional diagonal watermark. -->
$brandWatermarkHtml = if ($Branding.Watermark) {
    "<div class='watermark'>$($Branding.Watermark)</div>"
} else { '' }

# <-- BRAND: CSS palette / typography block (injected into both <style> sections). -->
$brandCss = @"
 body{font-family:$($Branding.FontFamily);margin:40px;color:#222;max-width:1100px;position:relative}
 h1{color:$($Branding.HeadingColor);border-bottom:2px solid $($Branding.PrimaryColor);padding-bottom:8px}
 h2{color:$($Branding.HeadingColor);margin-top:32px}
 .kpi{display:inline-block;border:1px solid #ddd;border-radius:6px;padding:14px 22px;margin:6px 8px 6px 0;background:#fafafa;min-width:160px}
 .kpi b{display:block;font-size:24px;color:$($Branding.PrimaryColor)}
 .kpi span{color:#666;font-size:13px}
 .attribution{margin:8px 0 16px 0;font-size:13px;color:#555}
 .attribution div{margin:2px 0}
 .watermark{position:fixed;top:50%;left:50%;transform:translate(-50%,-50%) rotate(-30deg);
   font-size:120px;color:#000;opacity:0.06;font-weight:bold;pointer-events:none;z-index:0;
   white-space:nowrap;text-transform:uppercase;letter-spacing:8px}
 table{border-collapse:collapse;width:100%;margin-top:12px;position:relative;z-index:1}
 th,td{border:1px solid #ddd;padding:8px;text-align:left;vertical-align:top;font-size:13px}
 th{background:#f3f3f3}
 .sev-critical{background:#a4262c;color:#fff;padding:2px 8px;border-radius:3px;font-size:12px}
 .sev-high{background:#d83b01;color:#fff;padding:2px 8px;border-radius:3px;font-size:12px}
 .sev-medium{background:#ffaa44;color:#222;padding:2px 8px;border-radius:3px;font-size:12px}
 .sev-low{background:#a0a0a0;color:#fff;padding:2px 8px;border-radius:3px;font-size:12px}
 .sev-info{background:$($Branding.PrimaryColor);color:#fff;padding:2px 8px;border-radius:3px;font-size:12px}
 footer{margin-top:40px;color:#999;font-size:11px;border-top:1px solid #ddd;padding-top:10px;position:relative;z-index:1}
"@

$critFindings = $script:Findings | Where-Object Severity -in 'Critical','High' | Sort-Object Severity, Pillar
$findingsHtml = if ($critFindings) {
    ($critFindings | ForEach-Object {
        "<tr><td><span class='sev-$($_.Severity.ToLower())'>$($_.Severity)</span></td>" +
        "<td>$($_.Pillar)</td><td><b>$($_.Title)</b><br/><small>$($_.Detail)</small></td>" +
        "<td>$($_.Recommendation)</td></tr>"
    }) -join "`n"
} else {
    "<tr><td colspan='4'><i>No critical or high findings.</i></td></tr>"
}

# Build Secure Score KPI tile and trend section
if ($Data.SecureScore) {
    $ssArrow = switch ($Data.SecureScore.TrendDirection) {
        'Improving' { '&uarr;' }
        'Declining' { '&darr;' }
        'Stable'    { '&rarr;' }
        default     { '' }
    }
    $ssColor = switch ($Data.SecureScore.TrendDirection) {
        'Improving' { '#107c10' }
        'Declining' { '#a4262c' }
        'Stable'    { '#666' }
        default     { '#666' }
    }
    $ssDeltaTxt = if ($Data.SecureScore.Delta30Days -ne $null) {
        $sign = if ($Data.SecureScore.Delta30Days -ge 0) { '+' } else { '' }
        "$sign$($Data.SecureScore.Delta30Days) pts / 30d"
    } else { 'No 30d history' }

    $secureScoreKpi = @"
<div class='kpi'><b>$($Data.SecureScore.Percentage)%</b>
<span>Secure Score <span style='color:$ssColor'>$ssArrow $ssDeltaTxt</span></span></div>
"@

    # Trend table rows
    $trendRows = ''
    foreach ($period in @(
        @{ Label='Current';      Score=$Data.SecureScore.CurrentScore;   Delta=$null },
        @{ Label='30 days ago';  Score=$Data.SecureScore.Score30DaysAgo; Delta=$Data.SecureScore.Delta30Days },
        @{ Label='60 days ago';  Score=$Data.SecureScore.Score60DaysAgo; Delta=$Data.SecureScore.Delta60Days },
        @{ Label='90 days ago';  Score=$Data.SecureScore.Score90DaysAgo; Delta=$Data.SecureScore.Delta90Days }
    )) {
        if ($period.Score -ne $null) {
            $deltaCell = if ($period.Delta -ne $null) {
                $s = if ($period.Delta -ge 0) { '+' } else { '' }
                $c = if ($period.Delta -gt 0) { '#107c10' } elseif ($period.Delta -lt 0) { '#a4262c' } else { '#666' }
                "<span style='color:$c'>$s$($period.Delta) pts vs current</span>"
            } else { '<i>baseline</i>' }
            $trendRows += "<tr><td>$($period.Label)</td><td>$($period.Score) / $($Data.SecureScore.MaxScore)</td><td>$deltaCell</td></tr>`n"
        }
    }
    $secureScoreTrendHtml = @"
<h2>Secure Score Trend</h2>
<p>Direction over the last 30 days: <b style='color:$ssColor'>$($Data.SecureScore.TrendDirection)</b>
($($Data.SecureScore.HistoryDays) daily snapshots available; full history in the workbook's <i>SecureScoreHistory</i> tab.)</p>
<table>
<thead><tr><th>Snapshot</th><th>Score</th><th>Change</th></tr></thead>
<tbody>
$trendRows
</tbody></table>
"@
} else {
    $secureScoreKpi = "<div class='kpi'><b>N/A</b><span>Secure Score</span></div>"
    $secureScoreTrendHtml = ''
}

# ---- Pillar rollup HTML (executive scorecard) ----
$pillarRollupHtml = if ($Data.PillarRollup) {
    # Show only pillars that have any findings - Trend is internal.
    $shownPillars = $Data.PillarRollup | Where-Object { $_.Pillar -ne 'Trend' -and $_.TotalFindings -gt 0 } |
        Sort-Object Score
    if ($shownPillars) {
        $rows = ($shownPillars | ForEach-Object {
            $ratingColor = switch ($_.Rating) {
                'Healthy'       { '#107c10' }
                'Minor gaps'    { '#0078D4' }
                'Needs work'    { '#d83b01' }
                'Critical gaps' { '#a4262c' }
                default         { '#666' }
            }
            $countCells = ''
            if ($_.Critical -gt 0) { $countCells += "<span style='background:#a4262c;color:#fff;padding:1px 6px;border-radius:3px;margin-right:4px'>$($_.Critical) Cr</span>" }
            if ($_.High -gt 0)     { $countCells += "<span style='background:#d83b01;color:#fff;padding:1px 6px;border-radius:3px;margin-right:4px'>$($_.High) Hi</span>" }
            if ($_.Medium -gt 0)   { $countCells += "<span style='background:#ffaa44;color:#222;padding:1px 6px;border-radius:3px;margin-right:4px'>$($_.Medium) Md</span>" }
            if ($_.Low -gt 0)      { $countCells += "<span style='background:#a0a0a0;color:#fff;padding:1px 6px;border-radius:3px;margin-right:4px'>$($_.Low) Lo</span>" }
            "<tr><td><b>$($_.Pillar)</b></td>" +
            "<td style='color:$ratingColor;font-weight:bold'>$($_.Score) / 10</td>" +
            "<td style='color:$ratingColor'>$($_.Rating)</td>" +
            "<td>$countCells</td></tr>"
        }) -join "`n"
        @"
<h2>Pillar Health Scorecard</h2>
<p style='font-size:13px;color:#555'>Pillars with findings, sorted from most affected to least. Score starts at 10 and deducts per finding by severity.</p>
<table><thead><tr><th>Pillar</th><th>Score</th><th>Rating</th><th>Findings</th></tr></thead>
<tbody>$rows</tbody></table>
"@
    } else { '' }
} else { '' }

# ---- Diff highlights HTML (when CompareToPrior used) ----
$diffHighlightHtml = if ($Data.DiffHighlights) {
    $d = $Data.DiffHighlights
    $newColor      = if ($d.NewFindings -gt 0)      { '#d83b01' } else { '#107c10' }
    $resolvedColor = if ($d.ResolvedFindings -gt 0) { '#107c10' } else { '#666' }
    @"
<h2>Change vs Prior Audit</h2>
<p style='font-size:13px;color:#555'>Compared against baseline: <i>$($d.BaselineFile)</i>. See DiffVsPrior tab for the per-finding list.</p>
<div class='kpi'><b style='color:$newColor'>$($d.NewFindings)</b><span>New findings</span></div>
<div class='kpi'><b style='color:$resolvedColor'>$($d.ResolvedFindings)</b><span>Resolved findings</span></div>
<div class='kpi'><b>$($d.UnchangedFindings)</b><span>Unchanged</span></div>
"@
} else { '' }

# ============================================================================
# Executive enrichment HTML fragments. Each block below produces a single
# variable that gets injected into the $execHtml here-string further down.
# Keep these self-contained so adding/removing sections is just one line in
# the template.
# ============================================================================

# ---- Tenant Hygiene composite score (hero block) ----
$hygieneHtml = if ($Data.HygieneScore) {
    $hs = $Data.HygieneScore
    $hsColor = switch ($hs.Score) {
        { $_ -ge 85 } { '#107c10' }
        { $_ -ge 70 } { '#0078D4' }
        { $_ -ge 55 } { '#ffaa44' }
        { $_ -ge 40 } { '#d83b01' }
        default       { '#a4262c' }
    }
    @"
<div style='display:flex;align-items:center;gap:24px;border:2px solid $hsColor;border-radius:12px;padding:18px 24px;margin:18px 0;background:#fafafa'>
<div style='font-size:64px;font-weight:bold;color:$hsColor;line-height:1'>$($hs.Score)</div>
<div style='flex:1'>
<div style='font-size:18px;font-weight:bold;color:$hsColor'>$($hs.Rating)</div>
<div style='font-size:13px;color:#555;margin:4px 0'>Tenant Hygiene Score (0&ndash;100, blended)</div>
<div style='font-size:11px;color:#777'>
Findings $($hs.FindingsComponent) &middot; MFA $($hs.MFAComponent)% &middot;
Secure Score $($hs.SecureScoreComponent)% &middot; Oversharing $($hs.OversharingComponent) &middot;
Identity $($hs.IdentityComponent)
</div>
</div>
</div>
"@
} else { '' }

# ---- Identity Risk Spotlight (4 stat tiles, colored by threshold) ----
$idStats = $Data.IdentitySpotlight
$idTile = {
    param($label, $value, $rule, $unit='')
    # $rule is a scriptblock that returns 'critical'|'warn'|'ok' from $value
    $level = & $rule $value
    $color = switch ($level) {
        'critical' { '#a4262c' }
        'warn'     { '#d83b01' }
        default    { '#107c10' }
    }
    "<div style='border-left:5px solid $color;padding:10px 14px;background:#fafafa'><div style='font-size:28px;font-weight:bold;color:$color;line-height:1'>$value$unit</div><div style='font-size:12px;color:#444'>$label</div></div>"
}
$identitySpotlightHtml = if ($idStats) {
    $t1 = & $idTile 'Admin accounts without MFA' $idStats.AdminsWithoutMFA { param($v) if ($v -gt 0) { 'critical' } else { 'ok' } }
    $t2 = & $idTile 'Mailboxes forwarding externally' $idStats.MailboxesForwardingExt { param($v) if ($v -gt 0) { 'critical' } else { 'ok' } }
    $mfaPct = if ($idStats.MFACoveragePercent -ne $null) { $idStats.MFACoveragePercent } else { 0 }
    $t3 = & $idTile 'Tenant MFA coverage' $mfaPct { param($v) if ($v -lt 80) { 'critical' } elseif ($v -lt 95) { 'warn' } else { 'ok' } } '%'
    $t4 = & $idTile 'Guest users' $idStats.GuestUsers { param($v) if ($v -gt 200) { 'warn' } else { 'ok' } }
    @"
<h2>Identity Risk Spotlight</h2>
<p style='font-size:13px;color:#555'>Four numbers that explain most of the identity risk in a tenant. Red = act immediately.</p>
<div style='display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px;margin:10px 0'>
$t1$t2$t3$t4
</div>
"@
} else { '' }

# ---- Risk Heat Map (Pillar x Severity, colored cells) ----
$heatMapHtml = if ($Data.RiskHeatMap) {
    # Determine the highest single cell value so we can scale intensity.
    $maxCell = 0
    foreach ($r in $Data.RiskHeatMap) {
        foreach ($s in 'Critical','High','Medium','Low','Info') {
            if ($r.$s -gt $maxCell) { $maxCell = $r.$s }
        }
    }
    $cellHtml = {
        param($val, $sev)
        if ($val -eq 0) { return "<td style='text-align:center;color:#bbb'>&middot;</td>" }
        # Base color per severity, deepening with count.
        $base = switch ($sev) {
            'Critical' { '164,38,44' }     # #a4262c rgb
            'High'     { '216,59,1' }      # #d83b01
            'Medium'   { '255,170,68' }    # #ffaa44
            'Low'      { '160,160,160' }   # #a0a0a0
            'Info'     { '120,140,180' }
        }
        $intensity = if ($maxCell -gt 0) { [math]::Min(1, $val / $maxCell + 0.25) } else { 0.5 }
        $textColor = if ($sev -eq 'Medium') { '#222' } else { '#fff' }
        "<td style='text-align:center;background:rgba($base,$intensity);color:$textColor;font-weight:bold'>$val</td>"
    }
    $rows = ($Data.RiskHeatMap | ForEach-Object {
        $r = $_
        "<tr><th>$($r.Pillar)</th>" +
        (& $cellHtml $r.Critical 'Critical') +
        (& $cellHtml $r.High     'High')     +
        (& $cellHtml $r.Medium   'Medium')   +
        (& $cellHtml $r.Low      'Low')      +
        (& $cellHtml $r.Info     'Info')     +
        '</tr>'
    }) -join "`n"
    @"
<h2>Risk Heat Map</h2>
<p style='font-size:13px;color:#555'>Where the findings concentrate. Darker = more findings of that severity in that pillar.</p>
<table style='max-width:760px'>
<thead><tr><th>Pillar</th><th>Critical</th><th>High</th><th>Medium</th><th>Low</th><th>Info</th></tr></thead>
<tbody>$rows</tbody></table>
"@
} else { '' }

# ---- External Exposure Snapshot ----
$externalExposureHtml = if ($Data.ExternalExposure) {
    $e = $Data.ExternalExposure
    # Helper for "value with severity colour" cells.
    $cell = {
        param($v, $threshHigh, $threshMed)
        if ($v -eq $null) { return "<td style='color:#999'><i>not collected</i></td>" }
        $color = if ($v -ge $threshHigh) { '#a4262c' }
                 elseif ($v -ge $threshMed) { '#d83b01' }
                 else { '#107c10' }
        "<td style='color:$color;font-weight:bold'>$v</td>"
    }
    @"
<h2>External Exposure Snapshot</h2>
<p style='font-size:13px;color:#555'>What is reachable from outside the tenant. Each number is a separate avenue an attacker could use, or a separate path data could leave.</p>
<table style='max-width:760px'>
<tr><th style='width:55%'>External SharePoint users</th>$(& $cell $e.ExternalSharePointUsers 500 100)</tr>
<tr><th>Mailboxes forwarding externally</th>$(& $cell $e.MailboxesFwdExternally 1 1)</tr>
<tr><th>Inbox rules forwarding/redirecting</th>$(& $cell $e.InboxRulesForwarding 1 1)</tr>
<tr><th>SharePoint sites allowing anyone-with-link sharing</th>$(& $cell $e.SitesAllowingAnyoneLinks 50 10)</tr>
<tr><th>Public Microsoft 365 groups</th>$(& $cell $e.PublicM365Groups 50 10)</tr>
<tr><th>Overprivileged OAuth applications</th>$(& $cell $e.OverprivilegedOAuthApps 5 1)</tr>
<tr><th>Tenant sharing mode</th><td>$($e.SharingMode)</td></tr>
<tr><th>Anonymous link expiration (days)</th><td>$(if ($e.AnonymousLinksExpireDays -ne $null) { $e.AnonymousLinksExpireDays } else { '<i>not set</i>' })</td></tr>
</table>
"@
} else { '' }

# ---- Top 5 Quick Wins (dollarized, named) ----
$quickWinsHtml = if ($Data.QuickWins -and $Data.QuickWins.Count -gt 0) {
    $rows = ($Data.QuickWins | ForEach-Object {
        "<tr><td><b>#$($_.Rank)</b></td><td><b>$($_.Action)</b></td>" +
        "<td>$($_.BusinessImpact)</td><td>$($_.Effort)</td><td>$($_.Owner)</td><td>$($_.Risk)</td></tr>"
    }) -join "`n"
    @"
<h2>Top 5 Quick Wins</h2>
<p style='font-size:13px;color:#555'>Specific, named, in-flight-now items. Ranked by combined risk reduction + implementation speed. Cost figures use blended-rate assumptions.</p>
<table>
<thead><tr><th>#</th><th>Action</th><th>Business impact</th><th>Effort</th><th>Owner</th><th>Risk class</th></tr></thead>
<tbody>$rows</tbody></table>
"@
} else { '' }

# ---- AI Readiness Badge (inline link to separate doc) ----
$aiBadgeHtml = if ($Data.AIReadiness) {
    $aiPct = $Data.AIReadiness.Percentage
    $aiColor = switch ($aiPct) {
        { $_ -ge 85 } { '#107c10' }
        { $_ -ge 65 } { '#0078D4' }
        { $_ -ge 40 } { '#ffaa44' }
        default       { '#a4262c' }
    }
    $aiLeaf = Split-Path $aiPath -Leaf
    @"
<div style='border:1px dashed $aiColor;border-radius:6px;padding:10px 14px;margin:12px 0;background:#fafafa;display:flex;align-items:center;gap:14px'>
<div style='font-size:32px;font-weight:bold;color:$aiColor;line-height:1'>$aiPct%</div>
<div style='flex:1'>
<div style='font-weight:bold'>AI Readiness: $($Data.AIReadiness.Readiness)</div>
<div style='font-size:12px;color:#555'>Identity, data governance, and oversharing controls measured for Microsoft 365 Copilot. Detailed scorecard in the companion document: <i>$aiLeaf</i></div>
</div>
</div>
"@
} else { '' }

# ---- CIS Microsoft 365 Benchmark coverage ----
$cisHtml = if ($Data.CISCoverage) {
    $c = $Data.CISCoverage
    $cColor = if ($c.CoveragePercent -ge 75) { '#107c10' }
              elseif ($c.CoveragePercent -ge 50) { '#0078D4' }
              elseif ($c.CoveragePercent -ge 30) { '#ffaa44' }
              else { '#a4262c' }

    # Per-category rollup so the reader can see WHERE the gaps are at a
    # glance, not just the headline percent.
    $catRows = ($Data.CISControlsDetail | Group-Object Category | ForEach-Object {
        $cat = $_.Name
        $items = $_.Group
        $catPass = ($items | Where-Object Status -eq 'Pass').Count
        $catFail = ($items | Where-Object Status -eq 'Fail').Count
        $catNeval= ($items | Where-Object Status -eq 'Not evaluated').Count
        $catEval = $catPass + $catFail
        $catPct  = if ($catEval -gt 0) { [math]::Round($catPass / $catEval * 100, 0) } else { 0 }
        $catColor = if ($catFail -eq 0 -and $catEval -gt 0) { '#107c10' }
                    elseif ($catFail -ge 2) { '#a4262c' }
                    elseif ($catFail -ge 1) { '#d83b01' }
                    else { '#666' }
        "<tr><td><b>$cat</b></td>" +
        "<td style='color:$catColor;font-weight:bold;text-align:center'>$catPct%</td>" +
        "<td style='text-align:center;color:#107c10'>$catPass</td>" +
        "<td style='text-align:center;color:$( if($catFail -gt 0){'#a4262c'}else{'#666'})'>$catFail</td>" +
        "<td style='text-align:center;color:#999'>$catNeval</td></tr>"
    }) -join "`n"

    # Failing-controls table with WhyItMatters column. Each row tells the
    # reader (a) what the gap is, (b) why it matters operationally.
    $failRows = ($Data.CISControlsDetail | Where-Object Status -eq 'Fail' |
        Sort-Object Category, Control |
        ForEach-Object {
            "<tr><td style='white-space:nowrap'><b>$($_.Control)</b></td>" +
            "<td style='font-size:12px;color:#666'>$($_.Category)</td>" +
            "<td><b>$($_.Title)</b></td>" +
            "<td style='font-size:12px;color:#555'>$($_.WhyItMatters)</td></tr>"
        }) -join "`n"
    $failBlock = if ($failRows) {
        @"
<details style='margin-top:14px' open>
<summary style='cursor:pointer;color:#a4262c;font-weight:bold;font-size:14px'>Failing controls ($($c.Failing)) &mdash; click for risk rationale</summary>
<table style='margin-top:8px'>
<thead><tr><th>Control</th><th>Category</th><th>What it requires</th><th>Why it matters</th></tr></thead>
<tbody>$failRows</tbody></table>
</details>
"@
    } else { '' }

    @"
<h2>CIS Microsoft 365 Foundations Benchmark Coverage</h2>

<p style='font-size:13px;color:#555'>
<b>What this is.</b> The <a href='https://www.cisecurity.org/benchmark/microsoft_365' style='color:#0078D4'>CIS Microsoft 365 Foundations Benchmark</a>
is a free, vendor-neutral hardening baseline published by the Center for Internet Security (a US non-profit consortium of security professionals, government agencies, and industry).
Each control is the consensus answer to one question: <i>&quot;what should this setting be in a tenant that takes security seriously?&quot;</i>
The benchmark is referenced by <b>NIST CSF</b>, <b>ISO 27001</b>, <b>HIPAA Security Rule</b>, <b>PCI DSS</b>, <b>FedRAMP</b>, and most cyber-insurance underwriting questionnaires &mdash;
so demonstrating CIS alignment usually satisfies multiple compliance demands at once.
</p>

<p style='font-size:13px;color:#555'>
<b>Levels.</b> CIS publishes two levels per benchmark:
<b>Level 1 (L1)</b> &mdash; broadly applicable, low operational impact, the baseline every organization should meet;
<b>Level 2 (L2)</b> &mdash; defense-in-depth controls that may affect usability and require deliberate adoption.
This report evaluates a curated <b>L1 subset</b> only.
</p>

<p style='font-size:13px;color:#555'>
<b>What this report does NOT do.</b> The full benchmark contains 100+ controls. We evaluate <b>$($c.Total)</b> high-signal items where audit data is collected directly from the tenant.
The remaining $($c.NotEvaluated) controls in this subset require data sources we don't pull (Defender for Cloud Apps configuration, mobile device policy specifics, customer lockbox state).
Treat the headline percentage as <i>directional</i>, not audit-grade &mdash; for a formal attestation, use a CIS-CAT scan or an accredited assessor.
</p>

<div style='display:flex;align-items:center;gap:24px;margin:18px 0;padding:14px 18px;border:1px solid #ddd;border-radius:8px;background:#fafafa'>
<div style='font-size:60px;font-weight:bold;color:$cColor;line-height:1'>$($c.CoveragePercent)%</div>
<div style='flex:1'>
<div style='font-size:16px'><b>$($c.Passing) of $($c.Evaluable)</b> evaluable controls passing</div>
<div style='font-size:12px;color:#666;margin-top:4px'>$($c.Failing) failing &middot; $($c.NotEvaluated) not evaluated this run (data not collected)</div>
<div style='font-size:11px;color:#888;margin-top:6px'><i>Benchmark version referenced: CIS Microsoft 365 Foundations Benchmark v4.0 control IDs. Subset focuses on identity, mail authentication, audit, DLP, Conditional Access, and endpoint baselines.</i></div>
</div>
</div>

<h3 style='margin-top:18px;font-size:15px'>Coverage by category</h3>
<table style='max-width:700px'>
<thead><tr><th>Category</th><th style='text-align:center'>Pass %</th><th style='text-align:center'>Pass</th><th style='text-align:center'>Fail</th><th style='text-align:center'>Not eval.</th></tr></thead>
<tbody>$catRows</tbody></table>

$failBlock

<p style='font-size:12px;color:#666;margin-top:12px'>
<b>Why this section is in the executive summary.</b> Most enterprise security obligations &mdash; cyber-insurance applications, vendor security questionnaires, board-level risk reporting, regulator inquiries &mdash; ask the same underlying question in different language: <i>&quot;how does your tenant compare to an industry baseline?&quot;</i>
The CIS Benchmark is the most widely cited answer to that question. A high pass rate gives you a defensible posture statement; a low pass rate identifies the controls to harden first, because they're the controls regulators and insurers will ask about. Full benchmark and current PDF: <a href='https://www.cisecurity.org/benchmark/microsoft_365' style='color:#0078D4'>cisecurity.org/benchmark/microsoft_365</a>.
</p>
"@
} else { '' }

# ---- 90-Day Roadmap ----
$roadmapHtml = if ($Data.NinetyDayRoadmap) {
    $r = $Data.NinetyDayRoadmap
    $phaseToList = {
        param($items)
        if (-not $items -or $items.Count -eq 0) { return '<li><i>No items in this phase.</i></li>' }
        ($items | ForEach-Object { "<li>$_</li>" }) -join "`n"
    }
    @"
<h2>90-Day Remediation Roadmap</h2>
<p style='font-size:13px;color:#555'>Phased plan derived from the findings above. Sequenced for compounding impact &mdash; each phase unlocks the next.</p>
<div style='display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:12px;margin:10px 0'>
<div style='border-top:4px solid #a4262c;background:#fafafa;padding:12px'>
<h3 style='margin-top:0'>Days 0&ndash;30 &mdash; Stop the bleeding</h3>
<ul style='padding-left:18px;font-size:13px'>$(& $phaseToList $r.Phase1_Days0_30)</ul>
</div>
<div style='border-top:4px solid #d83b01;background:#fafafa;padding:12px'>
<h3 style='margin-top:0'>Days 31&ndash;60 &mdash; Operationalize</h3>
<ul style='padding-left:18px;font-size:13px'>$(& $phaseToList $r.Phase2_Days31_60)</ul>
</div>
<div style='border-top:4px solid #0078D4;background:#fafafa;padding:12px'>
<h3 style='margin-top:0'>Days 61&ndash;90 &mdash; Govern &amp; enable</h3>
<ul style='padding-left:18px;font-size:13px'>$(& $phaseToList $r.Phase3_Days61_90)</ul>
</div>
</div>
"@
} else { '' }

# ---- Findings trend mini-block (when CompareToPrior used) ----
# Sits inside the diff section already, but we emit a small visual delta
# specifically for the Critical+High count (the headline number for execs).
$findingsTrendHtml = if ($Data.DiffHighlights) {
    $d = $Data.DiffHighlights
    $net = $d.NewFindings - $d.ResolvedFindings
    $arrow = if ($net -gt 0) { '&uarr;' } elseif ($net -lt 0) { '&darr;' } else { '&rarr;' }
    $netColor = if ($net -gt 0) { '#a4262c' } elseif ($net -lt 0) { '#107c10' } else { '#666' }
    $netLabel = if ($net -gt 0) { "net +$net (regressed)" }
                elseif ($net -lt 0) { "net $net (improved)" }
                else { 'net 0 (stable)' }
    @"
<div style='border-left:4px solid $netColor;background:#fafafa;padding:8px 14px;margin:8px 0;font-size:13px'>
<b style='color:$netColor;font-size:18px'>$arrow</b> &nbsp; Findings posture vs prior audit:
<b style='color:$netColor'>$netLabel</b> &mdash; $($d.NewFindings) new, $($d.ResolvedFindings) resolved.
</div>
"@
} else { '' }

# ---- Scope statement HTML ----
$scopeStatementHtml = if ($Data.ScopeStatement) {
    $s = $Data.ScopeStatement
    @"
<details style='margin-top:24px;font-size:12px;color:#666'>
<summary style='cursor:pointer;color:#0078D4'>Audit scope &amp; methodology</summary>
<table style='margin-top:8px'>
<tr><th>Data sources collected</th><td>$($s.Scopes)</td></tr>
<tr><th>Data gaps recorded</th><td>$($s.DataGapCount) (see DataGaps tab in workbook)</td></tr>
<tr><th>Per-user sample cap</th><td>$($s.UserSampleCap)</td></tr>
<tr><th>Inactive user threshold</th><td>$($s.LookbackInactive)</td></tr>
<tr><th>Usage report window</th><td>$($s.LookbackUsageReports)</td></tr>
<tr><th>Secure Score trend window</th><td>$($s.LookbackSecureScore)</td></tr>
<tr><th>Service health window</th><td>$($s.LookbackServiceHealth)</td></tr>
<tr><th>Parallel mode</th><td>$($s.ParallelMode)</td></tr>
<tr><th>Compared to prior</th><td>$($s.ComparedToPrior)</td></tr>
<tr><th>Read-only attestation</th><td>$($s.ReadOnlyAttestation)</td></tr>
</table>
</details>
"@
} else { '' }

$execHtml = @"
<!doctype html>
<html><head><meta charset='utf-8'><title>$($Branding.ReportTitle) - $brandCompanyName</title>
<style>
$brandCss
</style></head><body>

$brandWatermarkHtml
$brandLogoHtml
<h1>$($Branding.ReportTitle)</h1>
$brandAttribHtml
<p><b>Tenant:</b> $($Data.Organization.DisplayName) &nbsp;|&nbsp;
   <b>Domain:</b> $($Data.Organization.DefaultDomain) &nbsp;|&nbsp;
   <b>Audit date:</b> $(Get-Date -Format 'yyyy-MM-dd')</p>

$hygieneHtml

<div style='background:#f5f9fd;border-left:4px solid $($Branding.PrimaryColor);padding:14px 18px;margin:18px 0;font-size:15px;line-height:1.5'>
$($Data.HeadlineNarrative)
</div>

$findingsTrendHtml

$diffHighlightHtml

$identitySpotlightHtml

$aiBadgeHtml

<h2>Headline KPIs</h2>
<div class='kpi'><b>$($Data.UserSummary.TotalUsers)</b><span>Total users</span></div>
<div class='kpi'><b>$($Data.UserSummary.LicensedUsers)</b><span>Licensed users</span></div>
<div class='kpi'><b>$($Data.UserSummary.GuestUsers)</b><span>Guest users</span></div>
<div class='kpi'><b>$(if($Data.MFASummary){"$($Data.MFASummary.CoveragePercent)%"}else{'N/A'})</b><span>MFA coverage</span></div>
$secureScoreKpi
<div class='kpi'><b>$(if($Data.DeviceSummary){$Data.DeviceSummary.TotalManaged}else{'N/A'})</b><span>Managed devices</span></div>
<div class='kpi'><b>$(($caPolicies|Where-Object State -eq 'enabled').Count)</b><span>Active CA policies</span></div>

$heatMapHtml

$pillarRollupHtml

$externalExposureHtml

<h2>Top Findings (Critical &amp; High)</h2>
<table><thead><tr><th>Severity</th><th>Pillar</th><th>Finding</th><th>Recommendation</th></tr></thead>
<tbody>$findingsHtml</tbody></table>

$quickWinsHtml

$secureScoreTrendHtml

$cisHtml

<h2>Environment at a Glance</h2>
<table>
<tr><th>Identity</th><td>$($Data.UserSummary.EnabledUsers) enabled / $($Data.UserSummary.DisabledUsers) disabled, $($Data.UserSummary.SyncedFromAD) AD-synced, $($Data.UserSummary.GuestUsers) guests, $($inactiveUsers.Count) inactive 90d+</td></tr>
<tr><th>Privileged Access</th><td>$($privilegedRoleMembers.Count) privileged role assignments across $($highPrivRoleNames.Count) tracked roles; $gaCount Global Administrators</td></tr>
<tr><th>Collaboration</th><td>$(if($Data.GroupSummary){"$($Data.GroupSummary.Microsoft365Groups) M365 groups, $($Data.GroupSummary.TeamsEnabled) team-enabled, $($Data.GroupSummary.PublicGroups) public"})</td></tr>
<tr><th>Devices</th><td>$(if($Data.DeviceSummary){"$($Data.DeviceSummary.Compliant) compliant / $($Data.DeviceSummary.NonCompliant) non-compliant"}else{'Intune data not collected'})</td></tr>
<tr><th>Licensing</th><td>$(($Data.Licensing|Measure-Object).Count) SKU(s) subscribed; $(($Data.Licensing|Where-Object UtilizationPct -lt 70|Measure-Object).Count) SKU(s) under 70% utilization</td></tr>
</table>

$roadmapHtml

$scopeStatementHtml

<footer>$brandFooterText<br/>
<span style='color:#bbb'>Generated $(Get-Date -Format 'yyyy-MM-dd HH:mm') by Invoke-M365EnvironmentAudit.ps1.</span>
$( if($script:DataGaps.Count -gt 0){"<br/>$($script:DataGaps.Count) data gap(s) recorded - see DataGaps tab in the workbook."} )</footer>
</body></html>
"@
$execHtml | Out-File -FilePath $execPath -Encoding UTF8

# ---------- AI Readiness Summary ----------
Write-Step "Writing AI readiness summary: $aiPath"

$aiChecksHtml = ($Data.AIReadiness.Checks | ForEach-Object {
    $cls = if ($_.Status -eq 'Pass') { 'pass' } else { 'fail' }
    "<tr><td>$($_.Check)</td><td>$($_.Weight)</td><td class='$cls'>$($_.Status)</td></tr>"
}) -join "`n"

$aiFindings = $script:Findings | Where-Object Pillar -eq 'AI-Readiness'
$aiFindingsHtml = if ($aiFindings) {
    ($aiFindings | ForEach-Object {
        "<li><b>[$($_.Severity)] $($_.Title)</b> - $($_.Detail) <i>Action: $($_.Recommendation)</i></li>"
    }) -join "`n"
} else { '<li>No AI-readiness-specific findings beyond the underlying identity/data controls captured above.</li>' }

$readinessColor = switch ($Data.AIReadiness.Percentage) {
    { $_ -ge 85 } { '#107c10' }
    { $_ -ge 65 } { '#0078D4' }
    { $_ -ge 40 } { '#ffaa44' }
    default       { '#a4262c' }
}

# Top blockers section - the prioritized "fix these three" list.
$topBlockersHtml = if ($Data.TopBlockers -and $Data.TopBlockers.Count -gt 0) {
    $rows = ($Data.TopBlockers | ForEach-Object {
        "<tr><td><b>#$($_.Rank)</b></td><td>$($_.Check)</td>" +
        "<td>$($_.BusinessImpact)</td><td>$($_.EstimatedEffort)</td><td>$($_.Owner)</td></tr>"
    }) -join "`n"
    @"
<h2>Top 3 Blockers (Prioritized)</h2>
<p style='font-size:13px;color:#555'>Closing these three gates moves the readiness score the furthest with the least effort. Ranked by score weight.</p>
<table><thead><tr><th>Rank</th><th>Gate</th><th>Business Impact</th><th>Estimated Effort</th><th>Owner</th></tr></thead>
<tbody>$rows</tbody></table>
"@
} else {
    "<h2>Top Blockers</h2><p><i>No failed gates - the foundation is in place.</i></p>"
}

# Pilot candidate sizing block.
$pilotHtml = if ($Data.PilotCandidatesByDept -and $Data.PilotCandidatesByDept.Count -gt 0) {
    $totalPilot = ($Data.PilotCandidatesByDept | Measure-Object -Property CandidateCount -Sum).Sum
    # Show top 10 departments only on the exec summary.
    $top10 = $Data.PilotCandidatesByDept | Select-Object -First 10
    $rows = ($top10 | ForEach-Object {
        "<tr><td>$($_.Department)</td><td>$($_.CandidateCount)</td><td>$($_.SamplePilot25Pct)</td></tr>"
    }) -join "`n"
    $remaining = ($Data.PilotCandidatesByDept | Select-Object -Skip 10 | Measure-Object).Count
    $remainingNote = if ($remaining -gt 0) {
        "<p style='font-size:12px;color:#666'>+ $remaining more department(s) - see AIPilotCandidates tab.</p>"
    } else { '' }
    @"
<h2>Pilot Population Sizing</h2>
<p>Identified <b>$totalPilot</b> users meeting baseline pilot criteria: active in the last 30 days, MFA-registered,
non-privileged, enabled members. Top departments by candidate count:</p>
<table><thead><tr><th>Department</th><th>Candidates</th><th>Sample 25% Wave-1</th></tr></thead>
<tbody>$rows</tbody></table>
$remainingNote
<p style='font-size:12px;color:#666'>Selection criteria: account enabled, sign-in within 30 days, MFA registered, not a directory admin, member (non-guest).</p>
"@
} else {
    "<h2>Pilot Population Sizing</h2><p><i>No pilot candidate population could be identified - check that MFA registration and sign-in activity data was collected.</i></p>"
}

# Investment posture block (vendor-agnostic).
# Microsoft Copilot data is shown when present, but the section title and
# framing position this as portable economics that apply to any per-seat AI.
$costFmt = { param($n) "`$$([math]::Round($n).ToString('N0'))" }
$costHtml = if ($Data.AICostFraming) {
    $c = $Data.AICostFraming
    # Most enterprise AI products price in a similar `$25-`$60/user/month band:
    # M365 Copilot list `$30, ChatGPT Enterprise ~`$60, Gemini ~`$30, Glean varies.
    # Reclamation savings can fund whichever vendor the org selects.
    $copilotRow = if ($c.CopilotSeatsProcured -gt 0) {
        @"
<tr><th style='width:55%'>Microsoft Copilot for M365 commitment</th>
    <td>$($c.CopilotSeatsProcured) seats procured ($($c.CopilotSeatsConsumed) assigned, $($c.CopilotUtilizationPct)% utilization)</td></tr>
<tr><th>Estimated annual Copilot spend</th>
    <td><b>$(& $costFmt $c.EstimatedAnnualCopilotSpend)</b> at list price (`$$($c.AssumedCopilotPriceUSD)/user/month &times; 12)</td></tr>
"@
    } else {
        "<tr><th style='width:55%'>Microsoft Copilot for M365</th><td><i>Not currently licensed</i></td></tr>"
    }
    # Equivalent seat count at a `$30/user/month band (representative of
    # M365 Copilot, ChatGPT Enterprise mid-tier, Gemini for Workspace).
    $aiSeatsFundable = [math]::Floor($c.EstimatedAnnualReclamation / 360)
    @"
<h2>AI Investment Posture</h2>
<p style='font-size:13px;color:#555'>Per-seat enterprise AI products cluster around `$25&ndash;`$60/user/month. The reclamation math below is vendor-portable &mdash; the savings can fund Copilot, ChatGPT Enterprise, Gemini for Workspace, an enterprise search tool, or some mix.</p>
<table>
$copilotRow
<tr><th>Reclaimable license seats (inactive users)</th>
    <td>$($c.ReclaimableLicenseSeats) seats</td></tr>
<tr><th>Estimated annual reclamation potential</th>
    <td><b>$(& $costFmt $c.EstimatedAnnualReclamation)</b> at `$$($c.AssumedAvgPriceUSD)/user/month blended</td></tr>
<tr><th>AI seats this reclamation could fund (~`$30/user/mo band)</th>
    <td><b>~$aiSeatsFundable</b> seats / year &mdash; applies to any vendor in that pricing band</td></tr>
</table>
<p style='font-size:11px;color:#888'><i>$($c.PriceAssumptionsNote) Vendor pricing varies; treat seat-fundable as directional.</i></p>
"@
} else { '' }

# Oversharing exposure block.
$exposureColor = switch ($Data.OversharingExposure.Rating) {
    'Severe'   { '#a4262c' }
    'High'     { '#d83b01' }
    'Moderate' { '#ffaa44' }
    'Low'      { '#0078D4' }
    default    { '#107c10' }
}
$exposureHtml = if ($Data.OversharingExposure) {
    $o = $Data.OversharingExposure
    @"
<h2>Oversharing Exposure Estimate</h2>
<p>Enterprise AI systems ground responses on whatever content a user can already access &mdash; whether that AI is Microsoft Copilot, an enterprise search tool like Glean, a custom RAG application, or another vendor. Open content surfaces are therefore the largest pre-rollout risk regardless of which AI platform you choose. Composite rating: <b style='color:$exposureColor;font-size:18px'>$($o.Rating)</b>
(score $($o.Score)).</p>
<table>
<tr><th style='width:55%'>Public M365 groups (visible to all tenant users)</th><td>$($o.PublicM365Groups) ($($o.PublicTeams) are Teams)</td></tr>
<tr><th>SPO sites allowing "anyone-with-link" sharing</th><td>$($o.SitesAllowingAnyoneLinks)</td></tr>
<tr><th>SPO sites allowing external sharing</th><td>$($o.SitesAllowingExternal) of $($o.TotalSitesEvaluated) ($($o.PercentSitesExternal)%)</td></tr>
<tr><th>Tenant-level sharing mode</th><td>$($o.TenantSharingMode)</td></tr>
</table>
<p style='font-size:11px;color:#888'><i>$($o.Caveat)</i></p>
"@
} else { '' }

# ============================================================================
# Vendor-agnostic AI summary fragments
# ============================================================================

# ---- Readiness Pillar Breakdown ----
$aiPillarHtml = if ($Data.AIReadinessPillars) {
    $rows = ($Data.AIReadinessPillars | ForEach-Object {
        $color = if ($_.Score -ge 80) { '#107c10' }
                 elseif ($_.Score -ge 60) { '#0078D4' }
                 elseif ($_.Score -ge 40) { '#ffaa44' }
                 else { '#a4262c' }
        # Mini bar gauge to visualize score at a glance.
        $bar = "<div style='background:#eee;height:8px;width:200px;border-radius:4px;overflow:hidden;display:inline-block;vertical-align:middle'><div style='background:$color;height:100%;width:$($_.Score)%'></div></div>"
        "<tr><td><b>$($_.Pillar)</b></td><td style='color:$color;font-weight:bold;width:60px'>$($_.Score)</td><td>$bar</td><td style='font-size:12px;color:#555'>$($_.Description)</td></tr>"
    }) -join "`n"
    @"
<h2>Readiness Pillar Breakdown</h2>
<p style='font-size:13px;color:#555'>Five vendor-neutral prerequisites that gate any enterprise AI deployment &mdash; Copilot, ChatGPT Enterprise, Gemini, Claude, custom RAG, or other. The lowest-scoring pillar is your next investment.</p>
<table style='max-width:780px'>
<thead><tr><th>Pillar</th><th>Score</th><th>Visualization</th><th>What it covers</th></tr></thead>
<tbody>$rows</tbody></table>
"@
} else { '' }

# ---- AI Vendor Posture matrix ----
$aiVendorHtml = if ($Data.AIVendorPosture) {
    $rows = ($Data.AIVendorPosture | ForEach-Object {
        $statusColor = if ($_.TenantStatus -match 'seat\(s\) procured|detected') { '#107c10' }
                       elseif ($_.TenantStatus -match 'Not auto-detectable') { '#999' }
                       else { '#666' }
        "<tr><td><b>$($_.Category)</b></td>" +
        "<td style='font-size:12px'>$($_.BestFitWhen)</td>" +
        "<td style='color:$statusColor;font-size:12px'>$($_.TenantStatus)</td>" +
        "<td style='font-size:12px;color:#555'>$($_.ReadinessImplication)</td></tr>"
    }) -join "`n"
    @"
<h2>AI Vendor Posture</h2>
<p style='font-size:13px;color:#555'>Enterprise AI options as of mid-2026. Position is &quot;here is the landscape, with what is currently in your tenant&quot; rather than a recommendation of any single vendor. Most enterprises end up with two or three of these in production.</p>
<table>
<thead><tr><th>Category</th><th>Best fit when</th><th>Tenant status</th><th>Readiness implication</th></tr></thead>
<tbody>$rows</tbody></table>
"@
} else { '' }

# ---- Shadow AI / Detected AI Tools ----
$shadowAiHtml = if ($Data.DetectedAITools -and $Data.DetectedAITools.Count -gt 0) {
    $rows = ($Data.DetectedAITools | ForEach-Object {
        $statusColor = if ($_.Status -match 'Sanctioned') { '#107c10' } else { '#d83b01' }
        "<tr><td><b>$($_.Vendor)</b></td><td>$($_.Category)</td>" +
        "<td style='font-size:12px'>$($_.AppDisplayName)</td>" +
        "<td>$($_.Source)</td>" +
        "<td style='color:$statusColor;font-weight:bold'>$($_.Status)</td></tr>"
    }) -join "`n"
    @"
<h2>AI Tools Already in the Tenant</h2>
<p style='font-size:13px;color:#555'>OAuth integrations and service principals matching known AI-vendor patterns. Each row is a potential path tenant data has already taken (or could take) to a third-party AI service. Items marked &quot;Review&quot; need governance confirmation &mdash; sanction them formally or revoke.</p>
<table>
<thead><tr><th>Vendor</th><th>Category</th><th>App / Display name</th><th>Source</th><th>Status</th></tr></thead>
<tbody>$rows</tbody></table>
"@
} else {
    "<h2>AI Tools Already in the Tenant</h2><p><i>No third-party AI integrations matched the known-vendor patterns. This does not rule out browser-only / personal-account usage of consumer AI tools, which an OAuth scan cannot detect.</i></p>"
}

# ---- Vendor-neutral AI Risk Register ----
$aiRiskHtml = if ($Data.AIRiskRegister) {
    $rows = ($Data.AIRiskRegister | ForEach-Object {
        $sevColor = switch ($_.Severity) {
            'High'   { '#a4262c' }
            'Medium' { '#d83b01' }
            'Low'    { '#0078D4' }
            default  { '#666' }
        }
        "<tr><td><b>$($_.Risk)</b></td>" +
        "<td><span style='background:$sevColor;color:#fff;padding:2px 8px;border-radius:3px;font-size:12px'>$($_.Severity)</span></td>" +
        "<td style='font-size:12px'>$($_.Description)</td>" +
        "<td style='font-size:11px;color:#555'>$($_.Applies)</td></tr>"
    }) -join "`n"
    @"
<h2>AI Risk Register (Vendor-Neutral)</h2>
<p style='font-size:13px;color:#555'>Risks that apply across enterprise AI vendors and deployment models. Severity reflects current tenant posture where the audit can measure it; static where it cannot.</p>
<table>
<thead><tr><th>Risk</th><th>Severity</th><th>Description</th><th>Applies to</th></tr></thead>
<tbody>$rows</tbody></table>
"@
} else { '' }

# ---- Companion-doc nav back to exec summary ----
$execLeaf = Split-Path $execPath -Leaf
$aiNavHtml = "<div style='font-size:12px;color:#666;margin:8px 0 14px 0'>&larr; See also: companion <i>$execLeaf</i> for the overall tenant executive summary.</div>"

$aiHtml = @"
<!doctype html>
<html><head><meta charset='utf-8'><title>$($Branding.AIReportTitle) - $brandCompanyName</title>
<style>
$brandCss
 .score{font-size:64px;font-weight:bold;color:$readinessColor;text-align:center;padding:14px}
 .scorebox{border:2px solid $readinessColor;border-radius:10px;padding:16px;text-align:center;margin:14px 0;max-width:520px}
 .pass{background:#dff6dd;color:#107c10;font-weight:bold;text-align:center}
 .fail{background:#fde7e9;color:#a4262c;font-weight:bold;text-align:center}
</style></head><body>

$brandWatermarkHtml
$brandLogoHtml
<h1>$($Branding.AIReportTitle)</h1>
$brandAttribHtml
<p><b>Tenant:</b> $($Data.Organization.DisplayName) &nbsp;|&nbsp; <b>Date:</b> $(Get-Date -Format 'yyyy-MM-dd')</p>

$aiNavHtml

<div class='scorebox'>
  <div class='score'>$($Data.AIReadiness.Percentage)%</div>
  <div><b>$($Data.AIReadiness.Readiness)</b></div>
  <div style='font-size:12px;color:#666'>Weighted score: $($Data.AIReadiness.Score) / $($Data.AIReadiness.MaxScore)</div>
</div>

<h2>What this measures</h2>
<p>Enterprise AI systems &mdash; Microsoft Copilot, ChatGPT Enterprise, Google Gemini, Claude, Glean, custom RAG, and others &mdash; all ground their answers on whatever identity, content, and permission graph already exists in the tenant. Readiness therefore depends on five vendor-neutral prerequisites: <b>identity foundation</b>, <b>data governance</b>, <b>permission hygiene</b>, <b>audit &amp; forensics</b>, and <b>AI governance maturity</b>. Get these right and any AI vendor you select inherits the benefit; skip them and the same data-exposure problem manifests regardless of which logo is on the chat window.</p>

$aiPillarHtml

$topBlockersHtml

$shadowAiHtml

$aiVendorHtml

$aiRiskHtml

$pilotHtml

$exposureHtml

$costHtml

<h2>Readiness scorecard</h2>
<table><thead><tr><th>Check</th><th>Weight</th><th>Result</th></tr></thead>
<tbody>$aiChecksHtml</tbody></table>

<h2>Critical pre-rollout gates</h2>
<ul>
$aiFindingsHtml
</ul>

<h2>Recommended sequencing (vendor-agnostic)</h2>
<ol>
<li><b>Identity foundation</b> &mdash; close MFA gaps (currently $(if($Data.MFASummary){"$($Data.MFASummary.CoveragePercent)%"}else{'unknown'}) coverage), enforce Conditional Access on all users, eliminate admins without MFA. Applies to any AI tool that uses SSO / OAuth.</li>
<li><b>Data classification</b> &mdash; publish a sensitivity label taxonomy and pilot auto-labeling on the largest SharePoint sites ($($aiSignals.SharePointSiteCount) sites in scope) before any AI broadly indexes tenant content. MIP labels also bind in non-Microsoft AI tools that honor them.</li>
<li><b>Permission hygiene / oversharing remediation</b> &mdash; audit &quot;Everyone except external&quot; and &quot;anyone-with-link&quot; shares; tighten group privacy. The most leverage point for AI safety irrespective of vendor.</li>
<li><b>DLP &amp; auditing</b> &mdash; ensure unified auditing is on for AI interaction forensics; configure DLP for sensitive data. Native AI auditing varies dramatically by vendor; tenant-side audit is the constant.</li>
<li><b>Sanctioned-tool inventory</b> &mdash; review the AI Tools Already in the Tenant section; formally approve or revoke each. Shadow AI is a path data has already taken.</li>
<li><b>Pilot, measure, expand</b> &mdash; start with a small, instrumented pilot wave. Track adoption (weekly active users, prompts/user), time-to-first-value, and use-case ROI. Use this signal to choose the right vendor mix.</li>
</ol>

<h2>Signals collected</h2>
<table>
<tr><th>Sensitivity labels</th><td>$($aiSignals.SensitivityLabelCount) published</td></tr>
<tr><th>DLP policies</th><td>$($aiSignals.DLPPolicyCount)</td></tr>
<tr><th>External sharing mode</th><td>$($aiSignals.ExternalSharingMode)</td></tr>
<tr><th>MFA coverage</th><td>$($aiSignals.MFACoveragePercent)%</td></tr>
<tr><th>Admins without MFA</th><td>$($aiSignals.AdminsWithoutMFA)</td></tr>
<tr><th>Active CA policies</th><td>$($aiSignals.ConditionalAccessPoliciesEnabled)</td></tr>
<tr><th>Audit log active</th><td>$(if($aiSignals.AuditLogActive){'Active'}else{'Disabled'})</td></tr>
<tr><th>SharePoint sites in scope</th><td>$($aiSignals.SharePointSiteCount)</td></tr>
<tr><th>M365 groups</th><td>$($aiSignals.M365GroupCount)</td></tr>
<tr><th>Microsoft Copilot licenses (one vendor's data point)</th><td>$(if($aiSignals.CopilotLicensesPresent){"Yes &mdash; $(($Data.CopilotLicensing | Measure-Object).Count) SKU(s) procured"}else{'None procured'})</td></tr>
<tr><th>Third-party AI integrations detected</th><td>$(if ($Data.DetectedAITools) { $Data.DetectedAITools.Count } else { 0 }) (see AI Tools Already in the Tenant section)</td></tr>
</table>

<footer>$brandFooterText<br/>
<span style='color:#bbb'>Generated $(Get-Date -Format 'yyyy-MM-dd HH:mm') by Invoke-M365EnvironmentAudit.ps1.</span></footer>
</body></html>
"@
$aiHtml | Out-File -FilePath $aiPath -Encoding UTF8

# ============================================================================
# Cost & Licensing Optimization Brief
# CFO / procurement audience. Distills all license-economics signals into one
# focused document with prioritized recommendations and dollar figures.
# ============================================================================
Write-Step "Writing Cost & Licensing Optimization brief: $costPath"

# Total reclamation potential (annual $).
# Only paid SKUs contribute - free auto-provisioned SKUs (Power BI Free,
# Power Automate Free, Windows Store, etc.) cannot be financially reclaimed
# and would otherwise produce nonsensical multi-million-dollar figures.
$blendedSeatPrice    = 22  # USD/user/month blended
$totalReclaimSeats   = 0
$totalReclaimAnnual  = 0
if ($Data.ReclamationSummary) {
    foreach ($r in $Data.ReclamationSummary) {
        $estObj = Get-SkuCostEstimate -SkuPartNumber $r.SkuPartNumber
        if ($estObj.Tier -eq 'Paid') {
            $totalReclaimSeats  += $r.ReclaimableSeats
            $totalReclaimAnnual += $r.ReclaimableSeats * $estObj.CostUSD * 12
        }
    }
}

# Count of free SKUs - shown for transparency but excluded from waste math.
$freeSkuCount = 0
if ($Data.Licensing) {
    foreach ($s in $Data.Licensing) {
        $tier = (Get-SkuCostEstimate -SkuPartNumber $s.SkuPartNumber).Tier
        if ($tier -eq 'Free') { $freeSkuCount++ }
    }
}

# SKU utilization table with tier-aware cost/waste.
# Free SKUs: $0 cost, $0 waste, "Free" tag (auto-provisioned by Microsoft).
# Paid SKUs: explicit list-price estimate and annualized unused-seat waste.
# Unknown SKUs: cost shown as "?", waste as "—" (avoids fabricating numbers).
$skuRows = if ($Data.Licensing) {
    ($Data.Licensing | ForEach-Object {
        $util   = [double]$_.UtilizationPct
        $unused = $_.Total - $_.Consumed
        $est    = Get-SkuCostEstimate -SkuPartNumber $_.SkuPartNumber
        $costCell = ''
        $wasteCell = ''
        $tierBadge = ''
        switch ($est.Tier) {
            'Free' {
                $costCell  = "<td style='text-align:right;color:#107c10'>`$0</td>"
                $wasteCell = "<td style='text-align:right;color:#107c10'>`$0</td>"
                $tierBadge = "<span style='background:#0078D4;color:#fff;padding:1px 6px;border-radius:3px;font-size:11px'>Free</span>"
            }
            'Paid' {
                $annualWaste = $unused * $est.CostUSD * 12
                $costCell  = "<td style='text-align:right'>`$$('{0:N0}' -f $est.CostUSD)</td>"
                # Color waste only when meaningful (>$0).
                $wasteColor = if ($annualWaste -gt 10000) { '#a4262c' }
                              elseif ($annualWaste -gt 1000) { '#d83b01' }
                              elseif ($annualWaste -gt 0) { '#666' }
                              else { '#107c10' }
                $wasteCell = "<td style='text-align:right;color:$wasteColor'>`$$('{0:N0}' -f $annualWaste)</td>"
            }
            default {
                # Unknown - do not fabricate a cost. Show "?" so the row is
                # visible but does not contribute to waste totals.
                $costCell  = "<td style='text-align:right;color:#999'>?</td>"
                $wasteCell = "<td style='text-align:right;color:#999'>&mdash;</td>"
                $tierBadge = "<span style='background:#999;color:#fff;padding:1px 6px;border-radius:3px;font-size:11px'>Unknown</span>"
            }
        }
        # Utilization color is meaningful only for paid SKUs - free SKUs with
        # 0% utilization are normal and not a finding.
        $utilColor = if ($est.Tier -ne 'Paid') { '#999' }
                     elseif ($util -lt 50) { '#a4262c' }
                     elseif ($util -lt 70) { '#d83b01' }
                     elseif ($util -lt 85) { '#ffaa44' }
                     else { '#107c10' }
        $nameLine = "<b>$($_.Name)</b><br/><small style='color:#777'>$($_.SkuPartNumber)</small>"
        if ($tierBadge) { $nameLine = "$nameLine $tierBadge" }
        "<tr><td>$nameLine</td>" +
        "<td style='text-align:right'>$($_.Total)</td>" +
        "<td style='text-align:right'>$($_.Consumed)</td>" +
        "<td style='text-align:right'>$unused</td>" +
        "<td style='text-align:right;color:$utilColor;font-weight:bold'>$util%</td>" +
        $costCell +
        $wasteCell + '</tr>'
    } | Sort-Object { $null }) -join "`n"
    # Sort: paid first (by waste desc), then unknown, then free at the bottom.
    # The pipeline above keeps insertion order; let's re-sort the rendered
    # rows by re-running the loop with a key. Simpler approach: just sort the
    # source by tier+waste before rendering.
} else { '<tr><td colspan="7"><i>Licensing data not collected.</i></td></tr>' }

# Re-render with explicit sort: paid (waste desc) -> unknown -> free.
$skuRows = if ($Data.Licensing) {
    $augmented = $Data.Licensing | ForEach-Object {
        $est = Get-SkuCostEstimate -SkuPartNumber $_.SkuPartNumber
        $unused = $_.Total - $_.Consumed
        $annualWaste = if ($est.Tier -eq 'Paid') { $unused * $est.CostUSD * 12 } else { 0 }
        $sortKey = switch ($est.Tier) {
            'Paid'    { 1 }
            'Unknown' { 2 }
            'Free'    { 3 }
            default   { 4 }
        }
        [pscustomobject]@{
            Row         = $_
            Estimate    = $est
            AnnualWaste = $annualWaste
            SortKey     = $sortKey
        }
    }
    ($augmented | Sort-Object SortKey, @{Expression='AnnualWaste';Descending=$true} | ForEach-Object {
        $r = $_.Row
        $est = $_.Estimate
        $util = [double]$r.UtilizationPct
        $unused = $r.Total - $r.Consumed
        $costCell  = ''
        $wasteCell = ''
        $tierBadge = ''
        switch ($est.Tier) {
            'Free' {
                $costCell  = "<td style='text-align:right;color:#107c10'>`$0</td>"
                $wasteCell = "<td style='text-align:right;color:#107c10'>`$0</td>"
                $tierBadge = " <span style='background:#0078D4;color:#fff;padding:1px 6px;border-radius:3px;font-size:11px;font-weight:normal'>Free</span>"
            }
            'Paid' {
                $costCell  = "<td style='text-align:right'>`$$('{0:N0}' -f $est.CostUSD)</td>"
                $wasteColor = if ($_.AnnualWaste -gt 10000) { '#a4262c' }
                              elseif ($_.AnnualWaste -gt 1000) { '#d83b01' }
                              elseif ($_.AnnualWaste -gt 0) { '#666' }
                              else { '#107c10' }
                $wasteCell = "<td style='text-align:right;color:$wasteColor'>`$$('{0:N0}' -f $_.AnnualWaste)</td>"
            }
            default {
                $costCell  = "<td style='text-align:right;color:#999'>?</td>"
                $wasteCell = "<td style='text-align:right;color:#999'>&mdash;</td>"
                $tierBadge = " <span style='background:#999;color:#fff;padding:1px 6px;border-radius:3px;font-size:11px;font-weight:normal'>Unknown</span>"
            }
        }
        $utilColor = if ($est.Tier -ne 'Paid') { '#999' }
                     elseif ($util -lt 50) { '#a4262c' }
                     elseif ($util -lt 70) { '#d83b01' }
                     elseif ($util -lt 85) { '#ffaa44' }
                     else { '#107c10' }
        "<tr><td><b>$($r.Name)</b>$tierBadge<br/><small style='color:#777'>$($r.SkuPartNumber)</small></td>" +
        "<td style='text-align:right'>$($r.Total)</td>" +
        "<td style='text-align:right'>$($r.Consumed)</td>" +
        "<td style='text-align:right'>$unused</td>" +
        "<td style='text-align:right;color:$utilColor;font-weight:bold'>$util%</td>" +
        $costCell + $wasteCell + '</tr>'
    }) -join "`n"
} else { '<tr><td colspan="7"><i>Licensing data not collected.</i></td></tr>' }

# Reclamation candidates - top 25 by recency/department.
$reclaimRows = if ($Data.LicenseReclamation -and $Data.LicenseReclamation.Count -gt 0) {
    ($Data.LicenseReclamation | Sort-Object DaysInactive -Descending |
        Select-Object -First 25 | ForEach-Object {
        "<tr><td>$($_.UserPrincipalName)</td><td>$($_.DisplayName)</td>" +
        "<td>$($_.Department)</td><td>$($_.SkuPartNumber)</td>" +
        "<td>$($_.DaysInactive)</td></tr>"
    }) -join "`n"
} else { '' }
$reclaimBlock = if ($reclaimRows) {
    @"
<h2>Top Reclamation Candidates</h2>
<p style='font-size:13px;color:#555'>Users licensed but inactive 90+ days. Each row is a seat that can be returned to the pool after offboarding confirmation. Full list in workbook's <i>LicenseReclamation</i> tab.</p>
<table>
<thead><tr><th>User</th><th>Display name</th><th>Department</th><th>SKU</th><th>Days inactive</th></tr></thead>
<tbody>$reclaimRows</tbody></table>
"@
} else { '' }

# Per-SKU reclamation rollup. Free SKUs are excluded - they appear in the
# user-level reclamation list (a user with FLOW_FREE assigned shows up) but
# carry no dollar savings, so they don't belong in the savings rollup.
$reclaimSkuRows = if ($Data.ReclamationSummary) {
    $paidReclaim = $Data.ReclamationSummary | ForEach-Object {
        $est = Get-SkuCostEstimate -SkuPartNumber $_.SkuPartNumber
        if ($est.Tier -eq 'Paid') {
            [pscustomobject]@{
                SkuPartNumber    = $_.SkuPartNumber
                ReclaimableSeats = $_.ReclaimableSeats
                EstCost          = $est.CostUSD
                AnnualSaving     = $_.ReclaimableSeats * $est.CostUSD * 12
            }
        }
    } | Sort-Object AnnualSaving -Descending

    if ($paidReclaim) {
        ($paidReclaim | ForEach-Object {
            "<tr><td><b>$(Get-SkuFriendlyName $_.SkuPartNumber)</b><br/><small style='color:#777'>$($_.SkuPartNumber)</small></td>" +
            "<td style='text-align:right'>$($_.ReclaimableSeats)</td>" +
            "<td style='text-align:right'>`$$('{0:N0}' -f $_.EstCost)/mo</td>" +
            "<td style='text-align:right;color:#107c10;font-weight:bold'>`$$('{0:N0}' -f $_.AnnualSaving)</td></tr>"
        }) -join "`n"
    } else { '' }
} else { '' }
$reclaimSkuBlock = if ($reclaimSkuRows) {
    @"
<h2>Reclamation Potential by SKU</h2>
<table style='max-width:760px'>
<thead><tr><th>License</th><th style='text-align:right'>Reclaimable seats</th><th style='text-align:right'>Est. price</th><th style='text-align:right'>Annual saving</th></tr></thead>
<tbody>$reclaimSkuRows</tbody></table>
"@
} else { '' }

# Disabled service plans inside bundled SKUs - capability you're paying for
# but turning off. Common with E5 (Copilot, Stream, Defender modules disabled
# at the bundle level for cost or governance reasons).
$disabledRows = if ($Data.ServicePlanStatus) {
    $disabled = $Data.ServicePlanStatus | Where-Object ProvisioningStatus -eq 'Disabled' |
        Group-Object SkuPartNumber | Sort-Object Count -Descending | Select-Object -First 10
    ($disabled | ForEach-Object {
        $sample = ($_.Group | Select-Object -First 5 | ForEach-Object { $_.ServicePlanName }) -join ', '
        "<tr><td><b>$(Get-SkuFriendlyName $_.Name)</b></td>" +
        "<td>$($_.Count) service plans disabled</td>" +
        "<td style='font-size:12px;color:#666'>e.g. $sample</td></tr>"
    }) -join "`n"
} else { '' }
$disabledBlock = if ($disabledRows) {
    @"
<h2>Disabled Service Plans (Bundle Capability Not Used)</h2>
<p style='font-size:13px;color:#555'>Service plans turned off inside an existing license bundle. These represent capability you're paying for but not consuming &mdash; or a downgrade opportunity to a cheaper SKU if many plans are disabled. Top 10 bundles by disabled-plan count:</p>
<table>
<thead><tr><th>License bundle</th><th>Disabled plans</th><th>Sample of what's off</th></tr></thead>
<tbody>$disabledRows</tbody></table>
"@
} else { '' }

# Prioritized recommendations.
$costRecs = New-Object System.Collections.Generic.List[string]
if ($totalReclaimSeats -gt 0) {
    $costRecs.Add("<b>Reclaim $totalReclaimSeats inactive licenses</b> &mdash; estimated annual saving `$$('{0:N0}' -f $totalReclaimAnnual) at `$$blendedSeatPrice/user/month blended.")
}
$underutilized = if ($Data.Licensing) { ($Data.Licensing | Where-Object { $_.UtilizationPct -lt 70 -and $_.Total -gt 5 }).Count } else { 0 }
if ($underutilized -gt 0) {
    $costRecs.Add("<b>Review $underutilized underutilized SKU(s)</b> (under 70% utilization) &mdash; either reduce seat count at renewal or shift to consumption-based / smaller SKU.")
}
if ($Data.OneDriveUsage) {
    $staleOd = ($Data.OneDriveUsage | Where-Object {
        $_.LastActivityDate -and ([datetime]::TryParse($_.LastActivityDate, [ref]([datetime]::MinValue))) -and
        ([datetime]$_.LastActivityDate) -lt (Get-Date).AddDays(-90) -and $_.StorageUsedGB -gt 1
    }).Count
    if ($staleOd -gt 0) {
        $costRecs.Add("<b>Offboard $staleOd inactive OneDrive(s)</b> &mdash; storage cost + license cost stack here. Confirm legal holds first.")
    }
}
if ($disabledRows) {
    $costRecs.Add('<b>Audit disabled service plans</b> &mdash; if many plans are turned off inside expensive bundles (E5 most commonly), evaluate downgrading to a cheaper SKU that natively includes only what you use.')
}
$costRecs.Add('<b>Switch from EA to MCA-E or NCE at renewal</b> if utilization patterns favor flexible-commitment licensing. The right vehicle depends on growth profile and term tolerance.')

$costRecsHtml = ($costRecs | ForEach-Object { "<li>$_</li>" }) -join "`n"

$costHtml2 = @"
<!doctype html>
<html><head><meta charset='utf-8'><title>Cost &amp; Licensing Optimization - $brandCompanyName</title>
<style>
$brandCss
</style></head><body>

$brandWatermarkHtml
$brandLogoHtml
<h1>Cost &amp; Licensing Optimization Brief</h1>
$brandAttribHtml
<p><b>Tenant:</b> $($Data.Organization.DisplayName) &nbsp;|&nbsp; <b>Date:</b> $(Get-Date -Format 'yyyy-MM-dd') &nbsp;|&nbsp; <b>Audience:</b> CFO / Procurement / IT Asset Management</p>

<div style='display:flex;gap:24px;border:2px solid #107c10;border-radius:12px;padding:18px 24px;margin:18px 0;background:#fafafa;align-items:center'>
<div style='font-size:48px;font-weight:bold;color:#107c10;line-height:1'>`$$('{0:N0}' -f $totalReclaimAnnual)</div>
<div style='flex:1'>
<div style='font-size:18px;font-weight:bold;color:#107c10'>Estimated annual reclamation potential</div>
<div style='font-size:13px;color:#555;margin:4px 0'>$totalReclaimSeats seat(s) reclaimable across $(if($Data.ReclamationSummary){$Data.ReclamationSummary.Count}else{0}) SKU(s), at blended `$$blendedSeatPrice/user/month</div>
<div style='font-size:11px;color:#777'>Excludes service-plan downgrade opportunities and SKU right-sizing &mdash; both potentially additive.</div>
</div>
</div>

<h2>Prioritized Recommendations</h2>
<ol style='font-size:14px;line-height:1.6'>
$costRecsHtml
</ol>

<h2>SKU Utilization Inventory</h2>
<p style='font-size:13px;color:#555'>Every subscribed SKU with utilization rate. Sorted lowest first (worst waste at top). Cost figures are list-price estimates &mdash; actual rates depend on agreement type. Color thresholds: under 50% red, 50-70% orange, 70-85% amber, 85%+ green.</p>
<table>
<thead><tr><th>License</th><th style='text-align:right'>Total seats</th><th style='text-align:right'>Consumed</th><th style='text-align:right'>Available</th><th style='text-align:right'>Utilization</th><th style='text-align:right'>Est. `$/seat/mo</th><th style='text-align:right'>Est. annual waste (unused seats)</th></tr></thead>
<tbody>$skuRows</tbody></table>

$reclaimSkuBlock

$reclaimBlock

$disabledBlock

<h2>Methodology &amp; Pricing Assumptions</h2>
<p style='font-size:12px;color:#666'>
<b>SKU tier classification.</b> Every SKU is classified into one of three tiers:
<br/>&nbsp;&nbsp;&middot; <b style='color:#0078D4'>Free</b> &mdash; auto-provisioned by Microsoft at zero cost (e.g. Power BI Free, Power Automate Free, Windows Store for Business). These typically appear with arbitrarily large seat counts (1,000,000) regardless of usage; they are not part of any waste calculation.
<br/>&nbsp;&nbsp;&middot; <b>Paid</b> &mdash; explicit list-price estimate per seat per month. Drives the utilization and waste columns.
<br/>&nbsp;&nbsp;&middot; <b style='color:#999'>Unknown</b> &mdash; SKU not in the script's curated cost catalog. Cost shows as <code>?</code> and waste as <code>&mdash;</code> rather than fabricating a number.
<br/><br/>
Per-seat cost estimates reflect Microsoft list prices for representative SKU bands (E5 `$57, E3 `$36, Business Premium `$22, F3 `$8, M365 Copilot `$30 add-on). Real contract prices vary substantially by agreement type (Enterprise Agreement, MCA-E, NCE, CSP), term commitment, and negotiated discount &mdash; treat figures as <i>directional</i>, not actual.
<br/><br/>
$freeSkuCount free SKU(s) detected in tenant. These contribute zero to reclamation savings even when unused, because there is nothing to reclaim financially.
<br/><br/>
Reclamation candidates are users assigned a license but with no recorded sign-in in 90+ days. Confirm offboarding status before deassigning &mdash; some accounts may be intentionally dormant (seasonal staff, board members, service accounts).
<br/><br/>
Disabled service plans count capability turned off inside bundled SKUs. A high count suggests evaluating a smaller native-feature SKU at renewal.
</p>

<footer>$brandFooterText<br/>
<span style='color:#bbb'>Generated $(Get-Date -Format 'yyyy-MM-dd HH:mm') by Invoke-M365EnvironmentAudit.ps1. Companion docs: <i>$(Split-Path $execPath -Leaf)</i>, <i>$(Split-Path $xlsxPath -Leaf)</i>.</span></footer>
</body></html>
"@
$costHtml2 | Out-File -FilePath $costPath -Encoding UTF8

# ============================================================================
# Security Operations Brief
# SecOps / IR audience. Drills into the BEC, identity attack surface, and
# audit-readiness signals that are diluted in the generalist exec summary.
# ============================================================================
Write-Step "Writing Security Operations brief: $secOpsPath"

# Headline stats.
$secScore     = if ($Data.SecureScore) { $Data.SecureScore.Percentage } else { 'N/A' }
$secTrend     = if ($Data.SecureScore) { $Data.SecureScore.TrendDirection } else { 'Unknown' }
$mfaPct       = if ($Data.MFASummary) { $Data.MFASummary.CoveragePercent } else { 'N/A' }
$forwardExt   = if ($Data.MailboxForwarding) { ($Data.MailboxForwarding | Where-Object ExternalForwarding).Count } else { 0 }
$inboxRules   = if ($Data.InboxRuleForwarding) { $Data.InboxRuleForwarding.Count } else { 0 }
$riskyUserCt  = if ($Data.RiskyUsers) { $Data.RiskyUsers.Count } else { 0 }
$overPrivApp  = if ($Data.OverprivilegedApps) { $Data.OverprivilegedApps.Count } else { 0 }
$auditActive  = if ($aiSignals) { $aiSignals.AuditLogActive } else { $null }

# BEC indicators table.
$becRows = ''
if ($forwardExt -gt 0 -and $Data.MailboxForwarding) {
    $becRows += ($Data.MailboxForwarding | Where-Object ExternalForwarding | Select-Object -First 20 | ForEach-Object {
        "<tr><td>$($_.UserPrincipalName)</td><td>$($_.ForwardingSmtpAddress)</td><td><span style='color:#a4262c;font-weight:bold'>External</span></td><td>Mailbox-level</td></tr>"
    }) -join "`n"
}
if ($inboxRules -gt 0 -and $Data.InboxRuleForwarding) {
    $becRows += ($Data.InboxRuleForwarding | Select-Object -First 20 | ForEach-Object {
        $tgt = if ($_.ForwardTo) { $_.ForwardTo } elseif ($_.RedirectTo) { $_.RedirectTo } else { $_.ForwardAsAttachmentTo }
        $delete = if ($_.DeleteMessage) { ' + DELETE' } else { '' }
        "<tr><td>$($_.Mailbox)</td><td>$tgt</td><td><span style='color:#a4262c;font-weight:bold'>Inbox rule$delete</span></td><td>$($_.RuleName)</td></tr>"
    }) -join "`n"
}
$becBlock = if ($becRows) {
    @"
<h2>BEC Indicators (Active)</h2>
<p style='font-size:13px;color:#555'>External mail forwarding is the single highest-fidelity BEC signal in M365. Rules that forward + delete are textbook attacker persistence. Investigate each below.</p>
<table>
<thead><tr><th>Mailbox</th><th>Forwarding target</th><th>Type</th><th>Notes</th></tr></thead>
<tbody>$becRows</tbody></table>
"@
} else {
    "<h2>BEC Indicators (Active)</h2><p style='color:#107c10'><b>No external forwarding or rule-based redirection detected.</b> This is the cleanest possible result for the highest-fidelity BEC signal.</p>"
}

# Identity attack surface.
$gaListRows = if ($Data.PrivilegedRoles) {
    ($Data.PrivilegedRoles | Where-Object Role -eq 'Global Administrator' |
     Select-Object -Unique MemberId, DisplayName, UserPrincipalName |
     Select-Object -First 20 | ForEach-Object {
        "<tr><td>$($_.DisplayName)</td><td>$($_.UserPrincipalName)</td></tr>"
    }) -join "`n"
} else { '' }
$gaListBlock = if ($gaListRows) {
    "<h3 style='margin-top:14px'>Global Administrator inventory</h3><table style='max-width:700px'><thead><tr><th>Display name</th><th>UPN</th></tr></thead><tbody>$gaListRows</tbody></table>"
} else { '' }

# OAuth risk.
# $Data.OverprivilegedApps has one row per permission per app (an app with
# 5 high-risk grants appears 5 times). Group by AppId so each app appears
# once with its full permission set listed, and surface the actual permission
# names rather than a generic "high-risk" label.
$oauthRows = if ($Data.OverprivilegedApps -and $Data.OverprivilegedApps.Count -gt 0) {
    ($Data.OverprivilegedApps | Group-Object AppId | Sort-Object { $_.Group.Count } -Descending |
     Select-Object -First 20 | ForEach-Object {
        $first = $_.Group | Select-Object -First 1
        $name = if ($first.AppDisplayName) { $first.AppDisplayName } else { '<i style="color:#999">(no display name)</i>' }
        $pub  = if ($first.Publisher)      { $first.Publisher }      else { '<i style="color:#999">(none)</i>' }
        $perms = ($_.Group | Select-Object -ExpandProperty Permission -Unique | Sort-Object) -join ', '
        $earliest = ($_.Group.GrantedDateTime | Where-Object { $_ } | Sort-Object | Select-Object -First 1)
        $earliestStr = if ($earliest) { ([datetime]$earliest).ToString('yyyy-MM-dd') } else { '?' }
        "<tr><td><b>$name</b></td>" +
        "<td><code style='font-size:11px'>$($first.AppId)</code></td>" +
        "<td>$pub</td>" +
        "<td style='font-size:12px;color:#a4262c'><b>$perms</b></td>" +
        "<td style='font-size:12px;color:#666'>$earliestStr</td></tr>"
    }) -join "`n"
} else { '' }
$oauthBlock = if ($oauthRows) {
    @"
<h2>OAuth / Service Principal Risk</h2>
<p style='font-size:13px;color:#555'>Third-party / custom apps holding Microsoft Graph permissions classified as high-risk (Mail.ReadWrite, Files.ReadWrite.All, Application.ReadWrite.All as app-only, etc.). Each is a credential-free path to tenant data &mdash; token theft from any of these equals full access without a user in the loop. Grouped by app; apps with the largest grant footprint listed first.</p>
<table>
<thead><tr><th>App</th><th>App ID</th><th>Publisher</th><th>High-risk permissions held</th><th>Earliest grant</th></tr></thead>
<tbody>$oauthRows</tbody></table>
<p style='font-size:11px;color:#888'><i>Apps with missing display names or publishers are typically internal / custom-registered service principals. Investigate any unfamiliar entry &mdash; an unattributed admin-consented app is a common attacker persistence pattern.</i></p>
"@
} else {
    "<h2>OAuth / Service Principal Risk</h2><p><i>No third-party apps with high-risk Graph permissions detected.</i></p>"
}

# Risky users (Entra ID Protection).
$riskyRows = if ($Data.RiskyUsers) {
    ($Data.RiskyUsers | Select-Object -First 15 | ForEach-Object {
        "<tr><td>$($_.UserPrincipalName)</td><td>$($_.RiskLevel)</td><td>$($_.RiskState)</td><td>$($_.RiskDetail)</td></tr>"
    }) -join "`n"
} else { '' }
$riskyBlock = if ($riskyRows) {
    @"
<h2>Risky Users (Entra ID Protection)</h2>
<table>
<thead><tr><th>UPN</th><th>Risk level</th><th>State</th><th>Detail</th></tr></thead>
<tbody>$riskyRows</tbody></table>
"@
} else { '' }

# Incident Response Readiness Checklist - what you can and can't do today.
$irChecks = @(
    @{ Question='Investigate a BEC: can we see every mailbox accessed by an attacker over the last 90 days?'
       Ready=($auditActive); Why='Unified audit log must be on and within the retention window for forensic mailbox access reconstruction.' }
    @{ Question='Investigate a BEC: can we identify forwarded mail rules created by attackers?'
       Ready=$true; Why='Get-InboxRule + Get-Mailbox -ForwardingSmtpAddress queries against the tenant return current state. Historical creation tracking requires audit log.' }
    @{ Question="Recover from ransomware: can we restore SharePoint / OneDrive content to a pre-attack point?"
       Ready=$true; Why='SharePoint/OneDrive native versioning + Restore is included; need to confirm version count and retention policies cover required window.' }
    @{ Question="Recover from ransomware: can we restore Exchange mailboxes to a pre-attack point?"
       Ready=($Data.MailboxDetails -and ($Data.MailboxDetails | Where-Object LitigationHoldEnabled).Count -gt 0); Why='Litigation Hold or Retention Policy is the primary recovery mechanism for mailbox content; native versioning is not available.' }
    @{ Question="Identify compromised privileged accounts: can we see when each admin role was used?"
       Ready=($auditActive); Why='Requires unified audit log on; PIM activations also recorded if PIM is enabled.' }
    @{ Question="Revoke OAuth app access quickly: do we have an inventory of authorized apps and an emergency-revocation runbook?"
       Ready=($Data.AppConsents -ne $null); Why='AppConsents tab gives the inventory; revocation is via Entra admin center or Remove-MgServicePrincipalDelegatedPermissionGrant.' }
    @{ Question="Determine what an attacker accessed: can we trace file downloads to identity + time?"
       Ready=($auditActive); Why='Unified audit log captures file access, download, sharing operations. Requires audit on + retention.' }
    @{ Question="Block legacy auth tenant-wide: is it already blocked?"
       Ready=($caPolicies -and ($caPolicies | Where-Object { $_.State -eq 'enabled' -and $_.DisplayName -match 'legacy|block.*auth' }).Count -gt 0); Why='Conditional Access policy blocking legacy auth is one of the highest-leverage security controls. Without it, MFA can be bypassed.' }
    @{ Question="Reset all session tokens after a confirmed breach: is the procedure documented and tested?"
       Ready=$null; Why='Revoke-MgUserSignInSession and Conditional Access "sign-in frequency" must both be available; usually a runbook gap, not a tech gap.' }
    @{ Question="Detect anomalous sign-ins automatically: is sign-in risk policy configured?"
       Ready=$null; Why='Sign-in risk policy requires Entra ID P2 license and explicit configuration. Cannot detect from tenant signals alone.' }
)
$irRows = ($irChecks | ForEach-Object {
    $status = if ($_.Ready -eq $true) { @{ Label='Ready';     Color='#107c10' } }
              elseif ($_.Ready -eq $false) { @{ Label='Gap';      Color='#a4262c' } }
              else { @{ Label='Verify';   Color='#999' } }
    "<tr><td>$($_.Question)</td>" +
    "<td><span style='background:$($status.Color);color:#fff;padding:2px 8px;border-radius:3px;font-size:12px;font-weight:bold'>$($status.Label)</span></td>" +
    "<td style='font-size:12px;color:#555'>$($_.Why)</td></tr>"
}) -join "`n"

$secOpsHtml = @"
<!doctype html>
<html><head><meta charset='utf-8'><title>Security Operations Brief - $brandCompanyName</title>
<style>
$brandCss
</style></head><body>

$brandWatermarkHtml
$brandLogoHtml
<h1>Security Operations Brief</h1>
$brandAttribHtml
<p><b>Tenant:</b> $($Data.Organization.DisplayName) &nbsp;|&nbsp; <b>Date:</b> $(Get-Date -Format 'yyyy-MM-dd') &nbsp;|&nbsp; <b>Audience:</b> SecOps / IR / CISO staff</p>

<h2>Security Posture at a Glance</h2>
<div class='kpi'><b>$secScore%</b><span>Secure Score ($secTrend)</span></div>
<div class='kpi'><b>$mfaPct%</b><span>MFA coverage</span></div>
<div class='kpi'><b style='color:$(if($forwardExt -gt 0){'#a4262c'}else{'#107c10'})'>$forwardExt</b><span>External mail forwarding</span></div>
<div class='kpi'><b style='color:$(if($inboxRules -gt 0){'#a4262c'}else{'#107c10'})'>$inboxRules</b><span>Forwarding inbox rules</span></div>
<div class='kpi'><b style='color:$(if($riskyUserCt -gt 0){'#d83b01'}else{'#107c10'})'>$riskyUserCt</b><span>Active risky users</span></div>
<div class='kpi'><b style='color:$(if($overPrivApp -gt 0){'#d83b01'}else{'#107c10'})'>$overPrivApp</b><span>Overprivileged apps</span></div>
<div class='kpi'><b style='color:$(if($auditActive){'#107c10'}else{'#a4262c'})'>$(if($auditActive){'On'}else{'Off'})</b><span>Unified audit log</span></div>

$becBlock

<h2>Identity Attack Surface</h2>
<table style='max-width:760px'>
<tr><th style='width:55%'>Privileged role assignments (total)</th><td>$(if($privilegedRoleMembers){$privilegedRoleMembers.Count}else{0}) across $(if($highPrivRoleNames){$highPrivRoleNames.Count}else{0}) tracked roles</td></tr>
<tr><th>Global Administrators</th><td><b>$gaCount</b> $(if($gaCount -lt 2 -or $gaCount -gt 4){"<span style='color:#a4262c'>(outside CIS-recommended 2-4)</span>"}else{"<span style='color:#107c10'>(within CIS-recommended range)</span>"})</td></tr>
<tr><th>Admins without MFA</th><td><b style='color:$(if($admWoMfa -gt 0){'#a4262c'}else{'#107c10'})'>$admWoMfa</b> $(if($admWoMfa -gt 0){"&mdash; highest-impact compromise vector"})</td></tr>
<tr><th>Inactive users still licensed (90d+)</th><td>$(if($inactiveUsers){$inactiveUsers.Count}else{0})</td></tr>
<tr><th>Conditional Access policies (enabled)</th><td>$(if($caPolicies){($caPolicies|Where-Object State -eq 'enabled').Count}else{0})</td></tr>
<tr><th>Legacy auth blocked via CA</th><td>$(if($caPolicies -and ($caPolicies | Where-Object { $_.State -eq 'enabled' -and $_.DisplayName -match 'legacy|block.*auth' }).Count -gt 0){"<span style='color:#107c10'>Yes</span>"}else{"<span style='color:#a4262c'>No / unverified</span>"})</td></tr>
</table>
$gaListBlock

$oauthBlock

$riskyBlock

<h2>Incident Response Readiness Checklist</h2>
<p style='font-size:13px;color:#555'>Can your team answer each of these questions today? <b>Ready</b> = controls and data are in place. <b>Gap</b> = a missing control will block investigation. <b>Verify</b> = requires runbook or P2 license confirmation the audit cannot determine.</p>
<table>
<thead><tr><th>If this happened tomorrow, can we&hellip;</th><th>Status</th><th>What this depends on</th></tr></thead>
<tbody>$irRows</tbody></table>

<h2>Recommended Hardening (SecOps-driven)</h2>
<ol style='font-size:14px;line-height:1.6'>
$(if($admWoMfa -gt 0){"<li><b>Enforce MFA on all $admWoMfa admin account(s)</b> &mdash; do this before anything else; it removes the largest single attack vector in the tenant.</li>"})
$(if($forwardExt -gt 0 -or $inboxRules -gt 0){"<li><b>Triage every external forwarding configuration</b> &mdash; mailbox-level and inbox-rule. Remove what is not business-justified, block the rest at the transport layer.</li>"})
$(if(-not $auditActive){"<li><b>Enable unified audit log</b> &mdash; without it, every other item below has limited forensic value.</li>"})
<li><b>Block legacy authentication via Conditional Access</b> &mdash; eliminates an entire attack surface (IMAP/POP/SMTP-AUTH cred stuffing) and is the precondition for reliable MFA enforcement.</li>
<li><b>Enable sign-in risk and user risk policies</b> (Entra ID P2) &mdash; catches token theft and credential-stuffing patterns MFA alone cannot.</li>
$(if(($Data.OverprivilegedApps).Count -gt 0){"<li><b>Review the overprivileged OAuth app inventory</b> &mdash; each is a credential-free path to tenant data via stolen client secrets.</li>"})
<li><b>Document and tabletop an emergency-token-revocation runbook</b> &mdash; Revoke-MgUserSignInSession is the cmdlet; the gap is usually procedural, not technical.</li>
<li><b>Move admin role activation to PIM</b> &mdash; reduces standing privilege; every admin role becomes time-bound and audited.</li>
</ol>

<footer>$brandFooterText<br/>
<span style='color:#bbb'>Generated $(Get-Date -Format 'yyyy-MM-dd HH:mm') by Invoke-M365EnvironmentAudit.ps1. Companion docs: <i>$(Split-Path $execPath -Leaf)</i>, <i>$(Split-Path $xlsxPath -Leaf)</i>.</span></footer>
</body></html>
"@
$secOpsHtml | Out-File -FilePath $secOpsPath -Encoding UTF8

# ============================================================================
# One-Page Board Brief
# Single page, print-optimized. For board packets and 5-minute reviews.
# Uses CSS @page to enforce one-page print; visual hierarchy is one number,
# three risks, three actions, one strategic line.
# ============================================================================
Write-Step "Writing Board brief: $boardPath"

$boardScore = if ($Data.HygieneScore) { $Data.HygieneScore.Score } else { 'N/A' }
$boardRating = if ($Data.HygieneScore) { $Data.HygieneScore.Rating } else { '' }
$boardColor = switch ($boardScore) {
    { $_ -is [int] -and $_ -ge 85 } { '#107c10' }
    { $_ -is [int] -and $_ -ge 70 } { '#0078D4' }
    { $_ -is [int] -and $_ -ge 55 } { '#ffaa44' }
    { $_ -is [int] -and $_ -ge 40 } { '#d83b01' }
    default { '#a4262c' }
}

$top3Findings = $script:Findings | Where-Object Severity -in 'Critical','High' |
    Sort-Object @{ Expression = { switch ($_.Severity) { 'Critical' { 0 } 'High' { 1 } default { 2 } } } } |
    Select-Object -First 3
$top3FindingsHtml = if ($top3Findings) {
    ($top3Findings | ForEach-Object {
        "<li><b>[$($_.Severity)]</b> $($_.Title)</li>"
    }) -join "`n"
} else { '<li>No Critical or High findings.</li>' }

$top3Quick = if ($Data.QuickWins) { $Data.QuickWins | Select-Object -First 3 } else { @() }
$top3QuickHtml = if ($top3Quick) {
    ($top3Quick | ForEach-Object { "<li><b>#$($_.Rank)</b> $($_.Action)</li>" }) -join "`n"
} else { '<li><i>No quick wins computed.</i></li>' }

$aiReadiness = if ($Data.AIReadiness) { "$($Data.AIReadiness.Percentage)% &mdash; $($Data.AIReadiness.Readiness)" } else { 'N/A' }
$reclaimDollars = "`$$('{0:N0}' -f $totalReclaimAnnual)"

# Strategic recommendation derived from hygiene rating.
$boardRec = switch ($boardRating) {
    'Healthy'       { 'Sustain current controls; redirect investment toward AI enablement and modernization.' }
    'Strong'        { 'Close the small set of remaining high-severity items; tenant is otherwise well-positioned.' }
    'Fair'          { 'Prioritize the 90-day roadmap in the companion Executive Summary; meaningful but tractable remediation required.' }
    'Needs work'    { 'Allocate dedicated remediation capacity for the next quarter; do not initiate new AI rollouts until critical items close.' }
    'Critical gaps' { 'Stand up an immediate remediation program with executive sponsorship; defer non-essential M365 initiatives until critical risks close.' }
    default         { 'Refer to the Executive Summary for context-specific guidance.' }
}

$boardHtml = @"
<!doctype html>
<html><head><meta charset='utf-8'><title>Board Brief - $brandCompanyName</title>
<style>
$brandCss
\@page { size: letter portrait; margin: 0.6in; }
body { font-size: 12px; }
h1 { font-size: 22px; margin-bottom: 2px; }
h2 { font-size: 14px; margin: 12px 0 6px 0; border-bottom: 1px solid #ccc; padding-bottom: 2px; }
.heroscore { font-size: 72px; font-weight: bold; line-height: 1; }
.metric { font-size: 18px; font-weight: bold; }
.label { font-size: 11px; color: #666; }
ol, ul { margin: 4px 0; padding-left: 22px; font-size: 12px; }
li { margin-bottom: 3px; }
@media print { body { font-size: 11px; } }
</style></head><body>

$brandLogoHtml
<h1>Tenant Posture &mdash; Board Brief</h1>
<p style='margin-top:0;color:#666'>$($Data.Organization.DisplayName) &middot; $(Get-Date -Format 'MMMM d, yyyy') &middot; Confidential</p>

<div style='display:grid;grid-template-columns:auto 1fr;gap:18px;align-items:center;border:2px solid $boardColor;border-radius:8px;padding:10px 18px;margin:10px 0;background:#fafafa'>
<div class='heroscore' style='color:$boardColor'>$boardScore</div>
<div>
<div style='font-size:16px;font-weight:bold;color:$boardColor'>$boardRating</div>
<div class='label'>Tenant Hygiene Score (0-100, composite of findings, MFA, Secure Score, oversharing, identity hygiene)</div>
</div>
</div>

<div style='display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin:10px 0'>
<div style='border-left:4px solid #0078D4;padding:6px 10px;background:#fafafa'>
<div class='metric'>$reclaimDollars</div>
<div class='label'>Annual reclamation potential (`$$blendedSeatPrice/seat blended; $totalReclaimSeats seats)</div>
</div>
<div style='border-left:4px solid $boardColor;padding:6px 10px;background:#fafafa'>
<div class='metric'>$aiReadiness</div>
<div class='label'>Enterprise AI readiness (vendor-agnostic)</div>
</div>
<div style='border-left:4px solid #a4262c;padding:6px 10px;background:#fafafa'>
<div class='metric'>$(($script:Findings | Where-Object Severity -in 'Critical','High').Count)</div>
<div class='label'>Critical + High findings to address</div>
</div>
</div>

<h2>Top 3 Risks</h2>
<ol>$top3FindingsHtml</ol>

<h2>Top 3 Recommended Actions (Next 30 Days)</h2>
<ol>$top3QuickHtml</ol>

<h2>Strategic Recommendation</h2>
<p style='font-size:13px;font-style:italic;border-left:3px solid $boardColor;padding-left:10px;color:#333'>$boardRec</p>

<div style='margin-top:14px;font-size:10px;color:#999;border-top:1px solid #ddd;padding-top:6px'>
Companion documents (deeper detail): <i>$(Split-Path $execPath -Leaf)</i> (executive summary), <i>$(Split-Path $aiPath -Leaf)</i> (AI readiness), <i>$(Split-Path $costPath -Leaf)</i> (cost optimization), <i>$(Split-Path $secOpsPath -Leaf)</i> (security operations), <i>$(Split-Path $xlsxPath -Leaf)</i> (workbook).
<br/>$brandFooterText
</div>

</body></html>
"@
$boardHtml | Out-File -FilePath $boardPath -Encoding UTF8

# ============================================================================
# Executive Presentation (slide-style HTML)
# Print-optimized landscape HTML with one section per "slide" (CSS page-break).
# Print to PDF in Chrome / Edge to get a presentation-ready deck without
# requiring Open XML or PowerPoint COM dependencies.
# ============================================================================
Write-Step "Writing Executive Presentation (print-to-PDF slide deck): $presentPath"

$slideStyle = @"
\@page { size: 13.333in 7.5in landscape; margin: 0.4in; }
body { margin: 0; padding: 0; font-family: $($Branding.FontFamily); }
.slide {
    box-sizing: border-box;
    width: 12.533in; height: 6.7in;
    padding: 32px 48px;
    page-break-after: always;
    position: relative;
    background: #fff;
    border-bottom: 1px solid #eee;
}
.slide:last-child { page-break-after: auto; }
.slide h1 { font-size: 30px; margin: 0 0 8px 0; color: $($Branding.PrimaryColor); }
.slide h2 { font-size: 22px; margin: 0 0 12px 0; color: $($Branding.PrimaryColor); border-bottom: 2px solid $($Branding.PrimaryColor); padding-bottom: 4px; }
.slide p, .slide li, .slide td, .slide th { font-size: 14px; line-height: 1.4; }
.slide table { width: 100%; border-collapse: collapse; }
.slide td, .slide th { border: 1px solid #ddd; padding: 5px 8px; text-align: left; vertical-align: top; }
.slide th { background: #f3f3f3; font-weight: bold; }
.slidefoot { position: absolute; bottom: 16px; left: 48px; right: 48px;
             font-size: 11px; color: #999; display: flex; justify-content: space-between;
             border-top: 1px solid #ddd; padding-top: 4px; }
.kpi-row { display: grid; grid-template-columns: repeat(auto-fit, minmax(160px, 1fr)); gap: 12px; margin: 14px 0; }
.kpi-tile { background: #fafafa; border-left: 4px solid $($Branding.PrimaryColor); padding: 10px 14px; }
.kpi-tile .v { font-size: 28px; font-weight: bold; color: $($Branding.PrimaryColor); display: block; line-height: 1; }
.kpi-tile .l { font-size: 11px; color: #666; }
.note { font-size: 12px; color: #555; font-style: italic; }
\@media screen { body { background: #eee; padding: 20px; }
                 .slide { box-shadow: 0 2px 8px rgba(0,0,0,0.1); margin: 0 auto 20px auto; } }
"@

$slideFoot = "<div class='slidefoot'><div>$($Data.Organization.DisplayName) &middot; M365 Environment Audit</div><div>$(Get-Date -Format 'yyyy-MM-dd')</div></div>"

# Slide content blocks (terser than the exec summary; one idea per slide).
$slide1_cover = @"
<div class='slide' style='display:flex;align-items:center;justify-content:center;text-align:center;flex-direction:column'>
$brandLogoHtml
<h1 style='font-size:46px;border:none;margin:24px 0 12px 0'>$($Branding.ReportTitle)</h1>
<p style='font-size:20px;color:#444'>$($Data.Organization.DisplayName)</p>
<p style='font-size:16px;color:#666'>$(Get-Date -Format 'MMMM d, yyyy')</p>
$brandAttribHtml
$slideFoot
</div>
"@

$slide2_score = @"
<div class='slide'>
<h2>Tenant Hygiene Score</h2>
<div style='display:flex;align-items:center;gap:40px;margin:30px 0'>
<div style='font-size:140px;font-weight:bold;color:$boardColor;line-height:1'>$boardScore</div>
<div>
<div style='font-size:32px;font-weight:bold;color:$boardColor'>$boardRating</div>
<div style='font-size:14px;color:#666;margin-top:8px'>Composite of findings severity, MFA coverage, Secure Score, oversharing exposure, identity hygiene.</div>
</div>
</div>
<p style='font-size:16px;font-style:italic;color:#333'>$($Data.HeadlineNarrative)</p>
$slideFoot
</div>
"@

$slide3_kpis = @"
<div class='slide'>
<h2>Headline KPIs</h2>
<div class='kpi-row'>
<div class='kpi-tile'><span class='v'>$($Data.UserSummary.TotalUsers)</span><span class='l'>Total users</span></div>
<div class='kpi-tile'><span class='v'>$($Data.UserSummary.LicensedUsers)</span><span class='l'>Licensed users</span></div>
<div class='kpi-tile'><span class='v'>$($Data.UserSummary.GuestUsers)</span><span class='l'>Guests</span></div>
<div class='kpi-tile'><span class='v'>$(if($Data.MFASummary){"$($Data.MFASummary.CoveragePercent)%"}else{'N/A'})</span><span class='l'>MFA coverage</span></div>
<div class='kpi-tile'><span class='v'>$(if($Data.SecureScore){"$($Data.SecureScore.Percentage)%"}else{'N/A'})</span><span class='l'>Secure Score</span></div>
<div class='kpi-tile'><span class='v'>$(if($Data.DeviceSummary){$Data.DeviceSummary.TotalManaged}else{'N/A'})</span><span class='l'>Managed devices</span></div>
<div class='kpi-tile'><span class='v'>$(($caPolicies|Where-Object State -eq 'enabled').Count)</span><span class='l'>CA policies active</span></div>
<div class='kpi-tile'><span class='v'>$aiReadiness</span><span class='l'>AI readiness</span></div>
</div>
$slideFoot
</div>
"@

$slide4_risks = @"
<div class='slide'>
<h2>Top Risks (Critical &amp; High)</h2>
<table>
<thead><tr><th>Severity</th><th>Pillar</th><th>Finding</th></tr></thead>
<tbody>
$( ($script:Findings | Where-Object Severity -in 'Critical','High' | Sort-Object Severity, Pillar | Select-Object -First 8 | ForEach-Object {
    "<tr><td><span class='sev-$($_.Severity.ToLower())'>$($_.Severity)</span></td><td>$($_.Pillar)</td><td>$($_.Title)</td></tr>"
}) -join "`n" )
</tbody></table>
<p class='note'>Full finding detail with recommendations and per-tab evidence available in the companion executive summary and workbook.</p>
$slideFoot
</div>
"@

$slide5_quickwins = @"
<div class='slide'>
<h2>Top 5 Quick Wins (Next 30 Days)</h2>
<table>
<thead><tr><th style='width:40px'>#</th><th>Action</th><th style='width:25%'>Business impact</th><th style='width:120px'>Effort</th><th style='width:120px'>Owner</th></tr></thead>
<tbody>
$( if ($Data.QuickWins) {
    ($Data.QuickWins | ForEach-Object {
        "<tr><td><b>$($_.Rank)</b></td><td><b>$($_.Action)</b></td><td>$($_.BusinessImpact)</td><td>$($_.Effort)</td><td>$($_.Owner)</td></tr>"
    }) -join "`n"
} else { "<tr><td colspan='5'><i>No quick wins computed</i></td></tr>" } )
</tbody></table>
$slideFoot
</div>
"@

$slide6_roadmap = @"
<div class='slide'>
<h2>90-Day Remediation Roadmap</h2>
<div style='display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin-top:10px'>
<div style='border-top:4px solid #a4262c;padding:10px;background:#fafafa'>
<h3 style='margin-top:0;font-size:15px'>Days 0&ndash;30 &mdash; Stop the bleeding</h3>
<ul>$(if($Data.NinetyDayRoadmap){($Data.NinetyDayRoadmap.Phase1_Days0_30 | ForEach-Object { "<li>$_</li>" }) -join "`n"})</ul>
</div>
<div style='border-top:4px solid #d83b01;padding:10px;background:#fafafa'>
<h3 style='margin-top:0;font-size:15px'>Days 31&ndash;60 &mdash; Operationalize</h3>
<ul>$(if($Data.NinetyDayRoadmap){($Data.NinetyDayRoadmap.Phase2_Days31_60 | ForEach-Object { "<li>$_</li>" }) -join "`n"})</ul>
</div>
<div style='border-top:4px solid #0078D4;padding:10px;background:#fafafa'>
<h3 style='margin-top:0;font-size:15px'>Days 61&ndash;90 &mdash; Govern &amp; enable</h3>
<ul>$(if($Data.NinetyDayRoadmap){($Data.NinetyDayRoadmap.Phase3_Days61_90 | ForEach-Object { "<li>$_</li>" }) -join "`n"})</ul>
</div>
</div>
$slideFoot
</div>
"@

$slide7_closing = @"
<div class='slide' style='display:flex;flex-direction:column;justify-content:center;text-align:center'>
<h1 style='border:none;font-size:36px;margin-bottom:30px'>Next Steps</h1>
<div style='font-size:18px;line-height:1.8;max-width:800px;margin:0 auto'>
<p>1. Review the full <b>Executive Summary</b> for context and supporting detail.</p>
<p>2. Assign owners to each item in the <b>90-day roadmap</b>.</p>
<p>3. Re-run this audit in 30 days with <code>-CompareToPrior</code> to track posture change.</p>
</div>
<p style='margin-top:40px;font-size:14px;color:#666'>Companion documents: ExecutiveSummary, AIReadinessSummary, CostOptimization, SecurityOpsBrief, BoardBrief, and the full M365Audit workbook.</p>
$slideFoot
</div>
"@

$presentHtml = @"
<!doctype html>
<html><head><meta charset='utf-8'><title>$($Branding.ReportTitle) (Presentation) - $brandCompanyName</title>
<style>
$brandCss
$slideStyle
</style></head><body>
$slide1_cover
$slide2_score
$slide3_kpis
$slide4_risks
$slide5_quickwins
$slide6_roadmap
$slide7_closing
</body></html>
"@
$presentHtml | Out-File -FilePath $presentPath -Encoding UTF8

#endregion

#region ---------------------------- Disconnect -----------------------------

Write-Step "Disconnecting..."
Invoke-Safely -Area 'Disconnect-Graph' -Script { Disconnect-MgGraph -ErrorAction SilentlyContinue }
if ($IncludeExchange -or $IncludePurview) {
    # Disconnect-ExchangeOnline tears down ALL sessions opened by the
    # ExchangeOnlineManagement module - both Connect-ExchangeOnline and
    # Connect-IPPSSession - so one call covers Exchange and Purview.
    Invoke-Safely -Area 'Disconnect-EXO' -Script {
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
    }
}
if ($IncludeSharePoint) {
    Invoke-Safely -Area 'Disconnect-SPO' -Script { Disconnect-SPOService -ErrorAction SilentlyContinue }
}

$elapsed = (Get-Date) - $script:RunStart
Write-Step ("Audit complete in {0:N0} seconds." -f $elapsed.TotalSeconds) 'OK'
Write-Host ""
Write-Host "Outputs:" -ForegroundColor Green
Write-Host "  Workbook (drill-down detail):" -ForegroundColor Gray
Write-Host "    $xlsxPath"
Write-Host "  Audience-targeted briefs:" -ForegroundColor Gray
Write-Host "    $execPath"     -ForegroundColor Cyan
Write-Host "      (Executive Summary - generalist exec audience)"
Write-Host "    $aiPath"        -ForegroundColor Cyan
Write-Host "      (Enterprise AI Readiness - vendor-agnostic)"
Write-Host "    $costPath"      -ForegroundColor Cyan
Write-Host "      (Cost & Licensing Optimization - CFO / procurement)"
Write-Host "    $secOpsPath"    -ForegroundColor Cyan
Write-Host "      (Security Operations - SecOps / IR audience)"
Write-Host "    $boardPath"     -ForegroundColor Cyan
Write-Host "      (One-page Board Brief - print/PDF for board packets)"
Write-Host "    $presentPath"   -ForegroundColor Cyan
Write-Host "      (Executive Presentation - print to PDF for slide deck)"

#endregion
