# 365Audit

![PowerShell](https://img.shields.io/badge/PowerShell-5.1%20%7C%207%2B-5391FE?logo=powershell&logoColor=white)
![Platform](https://img.shields.io/badge/platform-Windows-blue)
![License](https://img.shields.io/badge/license-BSL%201.1-green)
![Read-Only](https://img.shields.io/badge/tenant%20impact-read--only-brightgreen)
![PRs Welcome](https://img.shields.io/badge/PRs-welcome-blueviolet)

`Invoke-M365EnvironmentAudit.ps1` is a read-only administrative reporting script for a Microsoft 365 tenant. It connects with least-privilege, read-scoped APIs, enumerates tenant configuration and posture, and writes an Excel workbook plus a set of audience-targeted HTML briefs. It changes nothing in the tenant — every call is a `Get-*` / `.Read.All` operation, and a missing scope causes a section to be skipped and recorded rather than failing the run.

## Table of contents

- [What it produces](#what-it-produces)
- [How it stays read-only](#how-it-stays-read-only)
- [Prerequisites](#prerequisites)
- [Installation](#installation)
- [Usage](#usage)
- [Parameters](#parameters)
- [Required permissions](#required-permissions)
- [Disclaimer](#disclaimer)
- [Contributing](#contributing)
- [License](#license)

## What it produces

The script writes the following files to the output folder:

- `M365Audit_<tenant>_<date>.xlsx` — multi-tab drill-down workbook (40+ tabs)
- `ExecutiveSummary_<tenant>_<date>.html` — generalist executive audience
- `AIReadinessSummary_<tenant>_<date>.html` — vendor-agnostic AI readiness
- `CostOptimization_<tenant>_<date>.html` — CFO / procurement audience
- `SecurityOpsBrief_<tenant>_<date>.html` — SecOps audience
- `BoardBrief_<tenant>_<date>.html` — single-page board brief
- `ExecutivePresentation_<tenant>_<date>.html` — slide deck (print to PDF)

## How it stays read-only

- Uses Microsoft Graph scopes that end in `.Read.All` only.
- Never calls a `New-` / `Set-` / `Remove-` / `Update-` / `Add-` cmdlet against the tenant.
- Exchange Online and SharePoint Online connections use `Get-*` cmdlets exclusively.
- If a least-privilege scope is missing, the relevant section is skipped and recorded in the workbook's `DataGaps` tab instead of failing.

## Prerequisites

- Windows PowerShell 5.1 or PowerShell 7+
- Required modules: **Microsoft.Graph** and **ImportExcel**
- Optional modules, needed only when the matching switch is used:
  - **ExchangeOnlineManagement** — for `-IncludeExchange` and `-IncludePurview`
  - **Microsoft.Online.SharePoint.PowerShell** — for `-IncludeSharePoint`

## Installation

```powershell
# Install the core modules (current user scope)
Install-Module Microsoft.Graph, ImportExcel -Scope CurrentUser

# Optional modules, only if you use the matching switches
Install-Module ExchangeOnlineManagement -Scope CurrentUser
Install-Module Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser

# Clone the repo
git clone https://github.com/MikeYeg/365Audit.git
cd 365Audit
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

## Required permissions

The signing-in account needs read access to the areas you enable. Typical least-privilege roles include Global Reader for Graph-based sections, View-Only or equivalent reader roles in Exchange Online and the Security & Compliance Center, and SharePoint Administrator (read use) for the SharePoint inventory. The script requests Graph scopes ending in `.Read.All` only and will record any scope it could not obtain in the workbook's `DataGaps` tab.

## Disclaimer

This script is provided as-is, without warranty of any kind. Although it is designed to be strictly read-only, you are responsible for reviewing it and running it in line with your organization's policies. Always review code before running it against a production tenant. The output may contain sensitive tenant information — store and share the generated files accordingly.

## Contributing

Issues and pull requests are welcome. For non-trivial changes, please open an issue first to discuss the proposed change. When contributing, preserve the read-only design — no cmdlet that modifies tenant state should be introduced.

## License

Business Source License 1.1 (BSL 1.1). The licensed work converts to Apache License 2.0 on the Change Date (2030-06-09). See the [`LICENSE`](LICENSE) file for full terms.
