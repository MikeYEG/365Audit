# 365Audit

`Invoke-M365EnvironmentAudit.ps1` is a read-only administrative reporting script for a Microsoft 365 tenant. It connects with least-privilege, read-scoped APIs, enumerates tenant configuration and posture, and writes an Excel workbook plus a set of audience-targeted HTML briefs. It changes nothing in the tenant — every call is a `Get-*` / `.Read.All` operation, and missing scopes cause a section to be skipped and recorded rather than failing.

## What it produces

The script writes the following files to the output folder:

- `M365Audit_<tenant>_<date>.xlsx` — multi-tab drill-down workbook (40+ tabs)
- `ExecutiveSummary_<tenant>_<date>.html` — generalist executive audience
- `AIReadinessSummary_<tenant>_<date>.html` — vendor-agnostic AI readiness
- `CostOptimization_<tenant>_<date>.html` — CFO / procurement audience
- `SecurityOpsBrief_<tenant>_<date>.html` — SecOps audience
- `BoardBrief_<tenant>_<date>.html` — single-page board brief
- `ExecutivePresentation_<tenant>_<date>.html` — slide deck (print to PDF)

## Prerequisites

- Windows PowerShell 5.1 or PowerShell 7+
- Required modules: **Microsoft.Graph** and **ImportExcel**
- Optional modules, needed only when the matching switch is used:
  - **ExchangeOnlineManagement** — for `-IncludeExchange` and `-IncludePurview`
  - **Microsoft.Online.SharePoint.PowerShell** — for `-IncludeSharePoint`

Install the core modules:

```powershell
Install-Module Microsoft.Graph, ImportExcel -Scope CurrentUser
```

## Usage

```powershell
# Basic run against the signed-in user's home tenant
.\Invoke-M365EnvironmentAudit.ps1

# Specific tenant, custom output folder, with Exchange and SharePoint
.\Invoke-M365EnvironmentAudit.ps1 -TenantId contoso.onmicrosoft.com `
    -OutputPath C:\Reports `
    -IncludeExchange `
    -IncludeSharePoint -SharePointAdminUrl https://contoso-admin.sharepoint.com
```

You will be prompted to sign in for each service the run touches. Use an account that holds the read-only roles needed for the sections you enable.

## Parameters

| Parameter | Description |
|---|---|
| `-TenantId` | Tenant ID (GUID) or primary domain. Defaults to the signed-in user's home tenant. |
| `-OutputPath` | Folder for output files. Defaults to the current directory; created if missing. |
| `-IncludeExchange` | Gather Exchange Online mailbox, transport, and DLP posture. Requires ExchangeOnlineManagement. |
| `-IncludeSharePoint` | Gather SharePoint Online sharing settings and site inventory. Requires the SharePoint module. |
| `-SharePointAdminUrl` | SharePoint admin URL (e.g. `https://contoso-admin.sharepoint.com`). Auto-derived if omitted. |
| `-IncludePurview` | Gather Microsoft Purview DLP policies, sensitive info types, and coverage matrix. Requires ExchangeOnlineManagement. |
| `-MaxUsers` | Cap on per-user detail enumeration. Default `5000`. |
| `-Parallel` | Run eligible sections in parallel (PowerShell 7+ only). |
| `-ThrottleLimit` | Max concurrent operations when `-Parallel` is set. Default `8`. |
| `-CompareToPrior` | Path to a prior workbook to produce a diff against the current run. |

## License

Business Source License 1.1 (BSL 1.1). See the `LICENSE` file for terms.
