# Find-SITs-SPOLists.ps1

Read-only scanner for **Sensitive Information Types (SITs)** in **SharePoint Online list item text**.

The script classifies list-item text by calling `Test-DataClassification` in Security & Compliance PowerShell and writes structured CSV reports for findings, coverage, and errors.

> **Important scope note**
> - This script performs **new classification at scan time**.
> - It does **not** read existing Purview labels/classifications from SharePoint content.
> - It does **not** evaluate DLP policy outcomes.

---

## What this script does

- Scans SharePoint Online lists (including hidden lists unless excluded by name).
- Excludes document libraries.
- Enumerates subsites recursively.
- Builds per-item text payloads from supported field types and submits those payloads to `Test-DataClassification`.
- Produces:
  - Findings report (one row per item/SIT match)
  - Coverage report (per-list scan status and completeness)
  - Errors report (site/web/list/item failures)
  - Log file

---

## What is and is not scanned

### Included

- Non-library SharePoint lists
- Subsites (recursive)
- Non-hidden fields with supported content types:
  - `Text`, `Note`, `Choice`, `MultiChoice`, `Number`, `Currency`, `DateTime`, `Boolean`
  - `URL`, `User`, `UserMulti`, `Lookup`, `LookupMulti`
  - `TaxonomyFieldType`, `TaxonomyFieldTypeMulti`
  - `Calculated`, `Geolocation`, `Facilities`

### Excluded / not scanned

- Document libraries and file contents
- Folders
- Attachments
- Hidden fields
- Certain technical fields intentionally excluded (`ID`, `ContentType`, `Attachments`, etc.)
- Unsupported visible field types (logged as coverage gaps)

---

## Prerequisites

### Runtime

- PowerShell 7+
- Network access to:
  - SharePoint Online
  - Exchange Online / Security & Compliance endpoints
  - PowerShell Gallery (if module auto-install is needed)

### Required modules

The script imports/install-checks:

- `PnP.PowerShell`
- `ExchangeOnlineManagement`

Additional requirement enforced by script logic:

- `ExchangeOnlineManagement` **3.0+** (`Get-ConnectionInformation` must be available)

Install manually if preferred:

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser
Install-Module ExchangeOnlineManagement -Scope CurrentUser
```

---

## Authentication model

The script has **two auth paths** for classification (`ModuleAuth`) and a fixed certificate-based auth path for SharePoint access.

### 1) SharePoint access (always app certificate)

`Connect-PnPOnline` is always called with:

- Client/App ID
- Tenant ID
- Certificate thumbprint

So SharePoint scanning uses app-only certificate auth regardless of `ModuleAuth`.

### 2) Classification access (`ModuleAuth`)

- `ModuleAuth = 'app'` (default):
  - Uses `Connect-ExchangeOnline` + `Connect-IPPSSession` with app ID + cert thumbprint + `ComplianceOrganization` (`*.onmicrosoft.com`)
- `ModuleAuth = 'user'`:
  - Uses signed-in user context for Security & Compliance session (`Connect-IPPSSession`) when needed

---

## App authentication requirements (critical)

For `ModuleAuth app`, the app must be configured for **both API permissions and supported Entra role assignments**.

### API permissions (Application permissions)

Grant admin consent for:

1. **Office 365 Exchange Online** → `Exchange.ManageAsApp`
2. **Microsoft Exchange Online Protection** → `Exchange.ManageAsApp`

If either is missing or not consented, app auth can fail.

### Entra directory role assignment for the app service principal

For Security & Compliance PowerShell (`Connect-IPPSSession`), assign a **supported** role to the app service principal, such as:

- Compliance Administrator (recommended)
- Security Administrator
- Security Reader
- Global Reader
- Global Administrator

If an unsupported role is assigned for this scenario, you can get:

`The role assigned to application <app-id> isn't supported in this scenario`

### Security & Compliance RBAC

The resulting role/RBAC combination must expose `Test-DataClassification`.

If the cmdlet is unavailable, the script fails fast with a prerequisite error.

---

## User authentication requirements (`ModuleAuth user`)

- Interactive sign-in ability for Security & Compliance PowerShell.
- Signed-in identity must have permission to run `Test-DataClassification`.
- SharePoint scanning still uses the configured app certificate auth.

---

## SharePoint permissions

For `Connect-PnPOnline` app-only certificate auth, grant SharePoint **Application** permission(s) to the same Entra app used by the script:

- **Minimum for explicit site scans (`-SiteList` / `-SiteListPath`)**:  
  `SharePoint -> Sites.Read.All` (Application)
- **Required for full tenant discovery (`Get-PnPTenantSite`)**:  
  `SharePoint -> Sites.FullControl.All` (Application)

Then grant **admin consent** for the selected permission(s).

These permissions are what enable the script to:

- Connect to each target site/web
- Read lists, fields, and list items
- Enumerate tenant sites when no explicit site list is provided

If tenant-wide site enumeration permissions are not available, provide explicit URLs with `-SiteList` or `-SiteListPath`.

---

## Configuration

Edit the **USER CONFIGURATION** region in [Find-SITs-SPOLists.ps1](./Find-SITs-SPOLists.ps1):

- `appID` - Entra app/client ID
- `tenant` - Tenant ID (GUID)
- `thumbprint` - Cert thumbprint used by app
- `tenantAdminUrl` - Tenant admin URL (needed for tenant-wide discovery)
- `ignoreListNames` - Lists to exclude by title
- Throttling controls:
  - `DelayBetweenLists`
  - `DelayBetweenSites`
  - `DelayBetweenItems`
  - `MaxRetryAttempts`
  - `BaseRetryDelay`
  - `PageSize`

Script parameters:

- `-ClassificationNames [string[]]` (optional SIT names/IDs to target)
- `-ReportDirectory [string]` (default: `$env:TEMP`)
- `-SiteList [string[]]` (optional explicit site URLs)
- `-SiteListPath [string]` (optional file with one site URL per line)
- `-ModuleAuth app|user` (default: `app`)
- `-ComplianceOrganization [string]` (required shape for app mode: `*.onmicrosoft.com`)

---

## Usage examples

### App auth + full tenant discovery

```powershell
.\Find-SITs-SPOLists.ps1 -ModuleAuth app -ComplianceOrganization 'contoso.onmicrosoft.com'
```

### User auth

```powershell
.\Find-SITs-SPOLists.ps1 -ModuleAuth user
```

### Explicit site list

```powershell
.\Find-SITs-SPOLists.ps1 -SiteList @(
  'https://contoso.sharepoint.com/sites/Finance',
  'https://contoso.sharepoint.com/sites/HR'
)
```

### Site list from file

```powershell
.\Find-SITs-SPOLists.ps1 -SiteListPath 'C:\Temp\sites.txt'
```

### Restrict to selected SITs

```powershell
.\Find-SITs-SPOLists.ps1 -ClassificationNames 'U.S. Social Security Number','Credit Card Number'
```

---

## Output files

Each run gets a unique timestamped prefix:

- `Find_SITs_SPOLists_<timestamp>_<suffix>_Findings.csv`
- `Find_SITs_SPOLists_<timestamp>_<suffix>_Coverage.csv`
- `Find_SITs_SPOLists_<timestamp>_<suffix>_Errors.csv`
- `Find_SITs_SPOLists_<timestamp>_<suffix>.log`

### Findings CSV

Contains match-level details such as:

- Site/web/list/item identifiers
- Fields scanned
- SIT name/ID
- Match count/confidence
- Full classification result JSON payload

### Coverage CSV

Contains list-level completeness and outcomes:

- Items read/classified
- Items without text
- Match/finding counts
- Item error counts
- SITs found
- Unsupported skipped fields

### Errors CSV

Structured failures with scope:

- `Prerequisite`, `Discovery`, `Site`, `SubsiteDiscovery`, `Web`, `List`, `Item`, `FieldCoverage`, etc.

---

## Failure behavior

- The script is designed to continue on many per-item/per-list failures and log them.
- If any scan errors are recorded, it ends with:
  - `Scan INCOMPLETE: <n> error(s)...`
- Treat incomplete scans as **non-authoritative** until errors are reviewed and remediated.

---

## Troubleshooting

### Error: role assigned to application isn't supported

Cause: app role assignment for Security & Compliance app-only auth is unsupported.

Fix:
1. Assign a supported Entra role to the app service principal (for example **Compliance Administrator**).
2. Verify both `Exchange.ManageAsApp` app permissions are present and admin-consented.
3. Wait for replication, start a fresh PowerShell session, and rerun.

### Error: `Test-DataClassification is unavailable`

Cause: missing Security & Compliance RBAC/cmdlet visibility.

Fix:
- Verify role/RBAC assignments and that the connection is to the correct tenant.

### Error: cannot verify classification command belongs to connected tenant

Cause: command/session mismatch or stale/multiple sessions.

Fix:
- Open a fresh shell and reconnect only to the intended tenant.

### No sites found / discovery failures

Cause: no eligible sites returned, invalid input URLs, or lack of tenant enumeration rights.

Fix:
- Provide explicit `-SiteList`/`-SiteListPath` and validate URLs.

---

## Security guidance

- Protect output reports and logs (they may contain sensitive match metadata).
- Do not commit tenant IDs, app IDs, thumbprints, or environment-specific values to public repositories.
- Do not commit secrets, private keys, or PFX passwords.
- Use least privilege for app role assignments and API permissions.

---

## References

- App-only auth for Exchange Online / Security & Compliance PowerShell:  
  https://learn.microsoft.com/powershell/exchange/app-only-auth-powershell-v2
- `Test-DataClassification` cmdlet reference:  
  https://learn.microsoft.com/powershell/module/exchangepowershell/test-dataclassification
- PnP PowerShell docs:  
  https://pnp.github.io/powershell/

