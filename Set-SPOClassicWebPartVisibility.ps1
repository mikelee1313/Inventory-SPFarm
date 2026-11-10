#requires -Modules PnP.PowerShell
<#
.SYNOPSIS
    Hides or shows the three classic Web Part types inventoried by Find-SPOClassicWebparts.ps1.

.DESCRIPTION
    Reads the discovery CSV and changes only the listed WebPartIds on their listed pages.
    Supported types are Script Editor, Content Editor, and Content Search. The current
    Web Part XML type is checked before modifying its Hidden property. Duplicate targets
    are processed once; parts already in the requested state are not modified.

    Use the original discovery CSV for both Hide and Show, or a filtered copy to target
    individual parts. Hidden parts remain on the page and retain their IDs and settings.
    Show sets Hidden to false; it does not reopen closed parts, restore deleted parts,
    change audience targeting, or override other reasons a part may not render.
    Hiding is not a security boundary and does not remove access to underlying content.

    Uses the same certificate-based app authentication as the discovery script.
    Edit the Tenant & Authentication configuration region before running. Authentication
    parameters are optional overrides for those configured values.
    Set adminPortalUrl in that region to the full HTTPS SharePoint admin portal URL.
    It defaults to the standard URL derived from tenant; replace it with the vanity
    admin portal URL when applicable. Site and page URLs still come from the CSV.
    The app needs permission to edit the target pages and manage tenant site settings
    (SharePoint application Sites.FullControl.All with admin consent).
    Before each visibility update, the script checks the owning site collection's
    custom-script setting through a separate tenant-admin connection. If blocked,
    it temporarily allows custom script and verifies the setting before saving.
    A finally block restores and verifies the original restriction even if the update
    fails. Sites already allowing custom script are left unchanged. This permission
    change affects the entire site collection, including its subsites.
    Restoration failures are reported as failed rows; restore the restriction manually
    before rerunning. Forced process termination cannot guarantee restoration.
    The script does not check in, publish, or approve pages automatically.

    Each outcome is immediately appended to an audit CSV, including the previous and
    requested Hidden values. Failed rows are reported and processing continues; any
    failures cause a terminating error at the end. Verification failures may occur after
    a change has been saved; review the audit and rerun to reconcile the current state.
    WhatIf still connects and reads Web Part state, and writes an audit, but never changes
    Web Parts or custom-script settings. It does not test tenant-admin permissions.
    Specify parameter names explicitly. To suppress confirmation, use -Confirm:$false
    (with a colon), not -Confirm $false.

.NOTES
Author: Mike Lee
Date: 11/10/26

.PARAMETER SiteListPath
    Path to a discovery CSV containing at least one row, with one row per Web Part.
    Unlike the discovery script's SiteListPath, this is a CSV, not a text list of URLs.

    Required columns:
    - SiteUrl: Full HTTPS URL of the site or subsite containing the page.
    - PageUrl: Full HTTPS URL of the .aspx page within SiteUrl, on the same host.
      URLs must not contain embedded credentials, query strings, or fragments.
    - WebPartId: Existing Web Part's non-empty GUID, not its title.
    - WebPartType: One of these exact type names:
      Microsoft.SharePoint.WebPartPages.ScriptEditorWebPart
      Microsoft.SharePoint.WebPartPages.ContentEditorWebPart
      Microsoft.Office.Server.Search.WebControls.ContentBySearchWebPart

    Example CSV (replace the sample GUID with the existing Web Part ID):
    SiteUrl,PageUrl,WebPartId,WebPartType
    https://contoso.sharepoint.com/sites/demo,https://contoso.sharepoint.com/sites/demo/SitePages/Home.aspx,11111111-2222-3333-4444-555555555555,Microsoft.SharePoint.WebPartPages.ScriptEditorWebPart

    The output from Find-SPOClassicWebparts.ps1 already contains these columns and
    can be used directly. Extra columns are ignored. Remove rows to target selected
    Web Parts, and reuse the same CSV with Action Show to unhide them.
.PARAMETER Action
    Hide sets Hidden to true. Show sets Hidden to false.
.PARAMETER ClientId
    Optional override for the configured appID.
.PARAMETER TenantId
    Optional override for the configured tenantid (Entra tenant ID or tenant domain).
.PARAMETER Thumbprint
    Optional override for the configured certificate thumbprint.
.PARAMETER OutputPath
    Audit CSV destination. Must not already exist. Defaults to a timestamped file
    next to the inventory. Parent directory must exist.
.PARAMETER MaxRetries
    Maximum retries after an initial request fails with HTTP 429 or 503.
.PARAMETER BaseDelaySeconds
    Initial exponential-backoff delay when Retry-After is unavailable.
.PARAMETER DelayBetweenWebParts
    Milliseconds to wait between targets.

.EXAMPLE
    .\Set-SPOClassicWebPartVisibility.ps1 -SiteListPath .\WebPartInventory.csv -Action Hide -WhatIf
.EXAMPLE
    .\Set-SPOClassicWebPartVisibility.ps1 -SiteListPath .\WebPartInventory.csv -Action Hide
.EXAMPLE
    .\Set-SPOClassicWebPartVisibility.ps1 -SiteListPath .\WebPartInventory.csv -Action Show
.EXAMPLE
    .\Set-SPOClassicWebPartVisibility.ps1 -SiteListPath .\WebPartInventory.csv -Action Hide -Confirm:$false
#>
#region Script Parameters
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium', PositionalBinding = $false)]
param(
    [Parameter(Mandatory)]
    [ValidateNotNullOrEmpty()]
    [string]$SiteListPath,
    [Parameter(Mandatory)]
    [ValidateSet('Hide', 'Show')]
    [string]$Action,
    [ValidateNotNullOrEmpty()]
    [string]$ClientId,
    [ValidateNotNullOrEmpty()]
    [string]$TenantId,
    [ValidateNotNullOrEmpty()]
    [string]$Thumbprint,
    [string]$OutputPath,
    [ValidateRange(0, 10)]
    [int]$MaxRetries = 5,
    [ValidateRange(1, 60)]
    [int]$BaseDelaySeconds = 2,
    [ValidateRange(0, 60000)]
    [int]$DelayBetweenWebParts = 100
)
#endregion

#region Configuration
#region Tenant & Authentication
$tenant = "m365cpi13246019"                              # Tenant name used for the default admin portal URL
$adminPortalUrl = "https://$tenant-admin.sharepoint.com" # Full admin portal URL; replace with the vanity admin URL if needed
$appID = "abc64618-283f-47ba-a185-50d935d51d57"           # Azure AD App Registration Client ID
$thumbprint = "B696FDCFE1453F3FBC6031F54DE988DA0ED905A9" # Certificate thumbprint
$tenantid = "9cfc42cb-51da-4055-87e9-b20a170b6ba3"       # Azure AD Tenant ID
#endregion

#region Configuration Validation & Authentication Overrides
$adminPortalUri = $null
if (-not [uri]::TryCreate($adminPortalUrl, [UriKind]::Absolute, [ref]$adminPortalUri) -or
    $adminPortalUri.Scheme -ne 'https' -or $adminPortalUri.UserInfo -or
    $adminPortalUri.Query -or $adminPortalUri.Fragment) {
    throw 'adminPortalUrl must be an absolute HTTPS admin portal URL without credentials, a query string, or a fragment.'
}

# PowerShell variable names are case-insensitive; restore explicit authentication overrides.
if ($PSBoundParameters.ContainsKey('ClientId')) {
    $ClientId = $PSBoundParameters['ClientId']
}
else {
    $ClientId = $appID
}
if ($PSBoundParameters.ContainsKey('TenantId')) {
    $tenantid = $PSBoundParameters['TenantId']
}
if ($PSBoundParameters.ContainsKey('Thumbprint')) {
    $thumbprint = $PSBoundParameters['Thumbprint']
}
foreach ($setting in 'ClientId', 'TenantId', 'Thumbprint') {
    if ([string]::IsNullOrWhiteSpace((Get-Variable -Name $setting -ValueOnly))) {
        throw "Authentication setting '$setting' must not be blank."
    }
}
#endregion
#endregion

#region Helper Functions
#region Throttle Handling
function Invoke-WithThrottleHandling {
    param([scriptblock]$Operation)

    for ($attempt = 0; ; $attempt++) {
        try {
            return & $Operation
        }
        catch {
            $exception = $_.Exception
            $response = $null
            while ($null -ne $exception) {
                if ($exception.PSObject.Properties['Response'] -and $exception.Response) {
                    $response = $exception.Response
                    break
                }
                $exception = $exception.InnerException
            }
            if ($null -eq $response -or [int]$response.StatusCode -notin 429, 503 -or $attempt -ge $MaxRetries) {
                throw
            }

            $wait = [math]::Pow(2, $attempt) * $BaseDelaySeconds
            $retryAfter = [string]($response.Headers['Retry-After'] -join '')
            $seconds = 0
            $date = [DateTimeOffset]::MinValue
            if ([int]::TryParse($retryAfter, [ref]$seconds)) {
                $wait = [math]::Max(0, $seconds)
            }
            elseif ([DateTimeOffset]::TryParse($retryAfter, [ref]$date)) {
                $wait = [math]::Max(0, [math]::Ceiling(($date - [DateTimeOffset]::UtcNow).TotalSeconds))
            }
            Write-Warning "Throttled (HTTP $([int]$response.StatusCode)). Retrying in $wait seconds ($($attempt + 1)/$MaxRetries)."
            Start-Sleep -Seconds $wait
        }
    }
}
#endregion

#region Web Part Type Parsing
function Get-ClassicWebPartTypeName {
    param([object]$WebPartXml)

    if ($WebPartXml -is [System.Xml.XmlNode]) {
        $document = [xml]$WebPartXml.OuterXml
    }
    else {
        $document = [xml]([string]$WebPartXml)
    }
    $node = $document.SelectSingleNode("//*[local-name()='type' and @name]")
    if ($node) {
        return ($node.Attributes['name'].Value -split ',')[0].Trim()
    }
    $node = $document.SelectSingleNode("//*[local-name()='TypeName' or local-name()='PartType']")
    if (-not $node) {
        throw 'Cannot determine the live Web Part type from its XML.'
    }
    return ($node.InnerText -split ',')[0].Trim()
}
#endregion

#region Web Part Visibility Inspection
function Get-WebPartHidden {
    param([string]$PageUrl, [guid]$Id, [object]$Connection)

    $definition = Get-PnPWebPart -ServerRelativePageUrl $PageUrl -Identity $Id -Connection $Connection -ErrorAction Stop
    if ($null -eq $definition -or $null -eq $definition.WebPart) {
        throw "Web Part $Id was not found on $PageUrl."
    }
    $null = Get-PnPProperty -ClientObject $definition.WebPart -Property Hidden -Connection $Connection -ErrorAction Stop
    if ($definition.WebPart.Hidden -isnot [bool]) {
        throw "Unable to read Hidden for Web Part $Id."
    }
    return $definition.WebPart.Hidden
}
#endregion

#region Custom Script Restriction Management
function Get-CustomScriptRestriction {
    param([string]$SiteUrl, [object]$AdminConnection)

    $siteProperties = Invoke-WithThrottleHandling {
        Get-PnPTenantSite -Identity $SiteUrl -Detailed -Connection $AdminConnection -ErrorAction Stop
    }
    $state = [string]$siteProperties.DenyAddAndCustomizePages
    if ($state -notin 'Enabled', 'Disabled') {
        throw "Cannot determine custom-script restriction for $SiteUrl (state '$state')."
    }
    return $state
}

function Set-CustomScriptRestriction {
    param([string]$SiteUrl, [bool]$Restricted, [object]$AdminConnection)

    $null = Invoke-WithThrottleHandling {
        Set-PnPSite -Identity $SiteUrl -NoScriptSite:$Restricted -Connection $AdminConnection -ErrorAction Stop
    }
    $expected = if ($Restricted) { 'Enabled' } else { 'Disabled' }
    for ($check = 0; $check -lt 12; $check++) {
        if ((Get-CustomScriptRestriction -SiteUrl $SiteUrl -AdminConnection $AdminConnection) -eq $expected) {
            return
        }
        if ($check -lt 11) {
            Start-Sleep -Seconds 5
        }
    }
    throw "Custom-script restriction on $SiteUrl did not become '$expected'."
}
#endregion
#endregion

#region Main Execution
#region Inventory Import & Schema Validation
$supportedTypes = @(
    'Microsoft.SharePoint.WebPartPages.ScriptEditorWebPart'
    'Microsoft.SharePoint.WebPartPages.ContentEditorWebPart'
    'Microsoft.Office.Server.Search.WebControls.ContentBySearchWebPart'
)
$inventoryFile = Get-Item -LiteralPath $SiteListPath -ErrorAction Stop
if ($inventoryFile.PSIsContainer) {
    throw 'SiteListPath must be a CSV file.'
}
$rows = @(Import-Csv -LiteralPath $inventoryFile.FullName -ErrorAction Stop)
if ($rows.Count -eq 0) {
    throw 'The inventory contains no Web Parts. Nothing was changed.'
}
foreach ($column in 'SiteUrl', 'PageUrl', 'WebPartId', 'WebPartType') {
    if ($rows[0].PSObject.Properties.Name -notcontains $column) {
        throw "Inventory is missing required column '$column'. Use the discovery CSV, not the audit CSV."
    }
}
#endregion

#region Target Validation & Deduplication
# Validate the entire input before making any remote changes.
$targets = [System.Collections.Generic.List[object]]::new()
$seen = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$rowNumber = 1
foreach ($row in $rows) {
    $rowNumber++
    $siteUri = $null
    $pageUri = $null
    $id = [guid]::Empty
    if (-not [uri]::TryCreate($row.SiteUrl, [UriKind]::Absolute, [ref]$siteUri) -or
        -not [uri]::TryCreate($row.PageUrl, [UriKind]::Absolute, [ref]$pageUri)) {
        throw "CSV row $rowNumber must have absolute SiteUrl and PageUrl values."
    }
    if ($siteUri.Scheme -ne 'https' -or $pageUri.Scheme -ne 'https' -or
        $siteUri.Authority -ne $pageUri.Authority -or
        $siteUri.UserInfo -or $pageUri.UserInfo -or
        $siteUri.Query -or $pageUri.Query -or $siteUri.Fragment -or $pageUri.Fragment -or
        -not $pageUri.AbsolutePath.StartsWith($siteUri.AbsolutePath.TrimEnd('/') + '/', [StringComparison]::OrdinalIgnoreCase) -or
        -not $pageUri.AbsolutePath.EndsWith('.aspx', [StringComparison]::OrdinalIgnoreCase)) {
        throw "CSV row $rowNumber must identify an HTTPS ASPX page within its SiteUrl, without query strings or fragments."
    }
    if (-not [guid]::TryParse($row.WebPartId, [ref]$id) -or $id -eq [guid]::Empty) {
        throw "CSV row $rowNumber has an invalid WebPartId."
    }
    if ($supportedTypes -notcontains $row.WebPartType) {
        throw "CSV row $rowNumber has an unsupported WebPartType '$($row.WebPartType)'."
    }
    if ($seen.Add("$($pageUri.AbsoluteUri)|$id")) {
        $targets.Add([pscustomobject]@{
            SiteUrl = $siteUri.AbsoluteUri.TrimEnd('/')
            PageUrl = $pageUri.AbsoluteUri
            PagePath = $pageUri.AbsolutePath
            WebPartId = $id
            WebPartType = $row.WebPartType
        })
    }
}
#endregion

#region Audit Output Initialization
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $inventoryFile.DirectoryName ("WebPartVisibility_{0}_{1}_{2}.csv" -f $Action, (Get-Date -Format 'yyyyMMdd_HHmmss_fff'), ([guid]::NewGuid().ToString('N').Substring(0, 8)))
}
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
$header = 'Timestamp,SiteUrl,PageUrl,WebPartId,WebPartType,Action,PreviousHidden,RequestedHidden,Status,Error'
$null = New-Item -Path $OutputPath -ItemType File -Value ($header + [Environment]::NewLine) -WhatIf:$false -Confirm:$false -ErrorAction Stop
Write-Host "Audit CSV: $OutputPath"
#endregion

#region Processing State
$hidden = $Action -eq 'Hide'
$connection = $null
$connectedSite = $null
$adminConnection = $null
$failures = 0
#endregion

#region Web Part Processing
foreach ($target in $targets) {
    #region Target Audit Record
    $restorationFailed = $false
    $result = [pscustomobject][ordered]@{
        Timestamp = [DateTimeOffset]::UtcNow.ToString('o')
        SiteUrl = $target.SiteUrl
        PageUrl = $target.PageUrl
        WebPartId = $target.WebPartId
        WebPartType = $target.WebPartType
        Action = $Action
        PreviousHidden = $null
        RequestedHidden = $hidden
        Status = 'Failed'
        Error = ''
    }
    #endregion
    try {
        #region Site Connection & Live Web Part Validation
        if ($connectedSite -ne $target.SiteUrl) {
            $connection = Invoke-WithThrottleHandling {
                Connect-PnPOnline -Url $target.SiteUrl -ClientId $ClientId -Tenant $TenantId -Thumbprint $Thumbprint -ReturnConnection -ErrorAction Stop
            }
            $connectedSite = $target.SiteUrl
        }
        $xml = Invoke-WithThrottleHandling {
            Get-PnPWebPartXml -ServerRelativePageUrl $target.PagePath -Identity $target.WebPartId -Connection $connection -ErrorAction Stop
        }
        $liveType = Get-ClassicWebPartTypeName $xml
        if ($liveType -ne $target.WebPartType -or $supportedTypes -notcontains $liveType) {
            throw "Live type '$liveType' does not match inventory type '$($target.WebPartType)'."
        }
        $result.PreviousHidden = Invoke-WithThrottleHandling {
            Get-WebPartHidden -PageUrl $target.PagePath -Id $target.WebPartId -Connection $connection
        }
        #endregion

        #region Visibility Update Decision
        if ($result.PreviousHidden -eq $hidden) {
            $result.Status = 'AlreadyInRequestedState'
        }
        elseif ($PSCmdlet.ShouldProcess("$($target.PageUrl) [$($target.WebPartId)]", "$Action Web Part (Hidden=$hidden)")) {
            #region Admin Connection & Original Custom Script State
            if ($null -eq $adminConnection) {
                $adminConnection = Invoke-WithThrottleHandling {
                    Connect-PnPOnline -Url $adminPortalUrl -ClientId $ClientId -Tenant $TenantId -Thumbprint $Thumbprint -ReturnConnection -ErrorAction Stop
                }
            }
            $siteCollection = Invoke-WithThrottleHandling {
                Get-PnPSite -Includes Url -Connection $connection -ErrorAction Stop
            }
            $siteCollectionUrl = [string]$siteCollection.Url
            if ([string]::IsNullOrWhiteSpace($siteCollectionUrl)) {
                throw "Cannot determine the owning site collection for $($target.SiteUrl)."
            }
            $originalRestriction = Get-CustomScriptRestriction -SiteUrl $siteCollectionUrl -AdminConnection $adminConnection
            $restoreRestriction = $false
            #endregion
            try {
                #region Temporary Custom Script Allowance
                if ($originalRestriction -eq 'Enabled') {
                    if (-not $PSCmdlet.ShouldProcess($siteCollectionUrl, 'Temporarily allow custom script; restore restriction after this Web Part update')) {
                        throw 'Custom-script permission change was declined. Web Part was not updated.'
                    }
                    # Track before the request: the server may save a change even if the response fails.
                    $restoreRestriction = $true
                    Write-Host "Temporarily allowing custom script: $siteCollectionUrl"
                    Set-CustomScriptRestriction -SiteUrl $siteCollectionUrl -Restricted $false -AdminConnection $adminConnection
                }
                #endregion

                #region Visibility Save & Verification
                $null = Invoke-WithThrottleHandling {
                    Set-PnPWebPartProperty -ServerRelativePageUrl $target.PagePath -Identity $target.WebPartId -Key Hidden -Value $hidden -Connection $connection -ErrorAction Stop
                }
                $verifiedHidden = Invoke-WithThrottleHandling {
                    Get-WebPartHidden -PageUrl $target.PagePath -Id $target.WebPartId -Connection $connection
                }
                if ($verifiedHidden -ne $hidden) {
                    throw "Verification failed: Hidden is $verifiedHidden; expected $hidden."
                }
                #endregion
            }
            finally {
                #region Custom Script Restriction Restoration
                if ($restoreRestriction) {
                    try {
                        Set-CustomScriptRestriction -SiteUrl $siteCollectionUrl -Restricted $true -AdminConnection $adminConnection
                        Write-Host "Restored custom-script restriction: $siteCollectionUrl"
                    }
                    catch {
                        $restorationFailed = $true
                        throw "RESTORATION FAILED on $siteCollectionUrl. Manually restore with Set-PnPSite -Identity '$siteCollectionUrl' -NoScriptSite:`$true using an admin connection. $($_.Exception.Message)"
                    }
                }
                #endregion
            }
            $result.Status = 'Updated'
        }
        else {
            $result.Status = if ($WhatIfPreference) { 'WhatIf' } else { 'Declined' }
        }
        #endregion
    }
    catch {
        $failures++
        $result.Error = $_.Exception.Message
        Write-Warning "Failed: $($target.PageUrl) [$($target.WebPartId)]: $($result.Error)"
    }
    #region Audit Persistence & Safety Stop
    # Audit failures terminate immediately rather than allowing unlogged changes.
    $result | Export-Csv -LiteralPath $OutputPath -Append -NoTypeInformation -Encoding utf8 -WhatIf:$false -Confirm:$false -ErrorAction Stop
    Write-Output $result
    if ($restorationFailed) {
        throw "Processing stopped because custom-script restriction could not be restored. $($result.Error) Audit CSV: $OutputPath"
    }
    Start-Sleep -Milliseconds $DelayBetweenWebParts
    #endregion
}
#endregion

#region Completion Summary
if ($failures -gt 0) {
    throw "$failures of $($targets.Count) Web Parts failed. Review the audit CSV: $OutputPath"
}
Write-Host "Completed $($targets.Count) unique Web Parts. Review statuses in: $OutputPath"
#endregion
#endregion
