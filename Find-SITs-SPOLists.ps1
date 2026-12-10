
<#
    .SYNOPSIS
        Reports sensitive information types (SITs) in SharePoint Online list-item text.

    .DESCRIPTION
        Read-only scan of all non-library lists, including hidden lists and subsites, in the
        configured sites. List-item field text is submitted to Test-DataClassification in your
        tenant's Security & Compliance session. This performs NEW classification; it does not
        retrieve existing Purview classifications or reproduce DLP policy evaluation.

        Text is classified once per item, combining field titles and display values so corroborating
        evidence can span columns. Supported non-hidden content columns are included; unsupported
        non-hidden columns are reported as incomplete coverage. Attachments, folders, document
        libraries, hidden technical columns, and file contents are NOT scanned. Built-in IDs,
        UI/link fields, attachment indicators, and calendar scheduling flags are intentionally
        excluded and do not count as coverage failures. Location and facility display text is scanned.
        Input field text is not logged. Classification responses may contain match evidence.

        Findings CSV contains one row per matching item/SIT result, with common result properties
        plus the complete classification result as JSON (the authoritative service response).
        Coverage CSV records each list's status, item totals, skipped fields, and distinct SIT names in SITsFound.
        Errors CSV records failed
        sites, webs, lists, and items; a partial scan is explicitly reported and terminates with
        an error after saving reports. Empty reports still have headers.

        The console shows site and list summaries, a working-item line before each item request,
        and live progress for the current list. Item totals are approximate: SharePoint's list
        count includes folders and can change during a scan. Detailed page and item progress is
        retained in the log and displayed with -Verbose.
        Progress updates occur between service calls; an in-flight call does not refresh the display.

        Protect the output directory: classification metadata and service error messages may
        be sensitive. No SharePoint content is modified.

        Missing required modules are installed from PSGallery for the current user, then imported.
        In user mode, if Test-DataClassification is unavailable, the script connects to Security &
        Compliance PowerShell and prompts for sign-in. App mode connects Exchange Online and
        Security & Compliance using the configured app and certificate. The command's REST connection must be identifiable
        and its tenant ID must match the configured SharePoint tenant. Unverifiable connections
        and legacy remote PowerShell sessions are not used.

    .PARAMETER ClassificationNames
        Optional exact SIT names or GUIDs, including custom SITs. Omit to test all available SITs.

    .PARAMETER ModuleAuth
        Authentication for Exchange Online and Security & Compliance: user (default) or app.
        App mode connects both services with the same app/client ID and certificate thumbprint
        as PnP. PnP authentication remains certificate-based in either mode.

    .PARAMETER ComplianceOrganization
        Tenant's primary onmicrosoft.com domain, required for app authentication.
        The app needs Exchange.ManageAsApp application permission with admin consent and
        appropriate Exchange/Security & Compliance roles exposing Test-DataClassification.
        SharePoint permissions alone do not grant classification access.

    .PARAMETER ReportDirectory
        Existing or new directory for timestamped CSV reports and log. Defaults to TEMP.

    .PARAMETER SiteList
        Optional array of SharePoint site URLs to scan. If neither this parameter nor SiteListPath
        is populated, all eligible tenant sites are enumerated and scanned.

    .PARAMETER SiteListPath
        Optional file containing one site URL per line. If SiteList is also supplied, the URLs from
        both sources are combined. Omit both site inputs to enumerate active, non-archived tenant
        sites, excluding OneDrive, redirect sites, and the system templates filtered below.
        An explicitly supplied empty file fails rather than scanning the tenant. These
        tenant-discovery filters do not apply to explicitly supplied URLs.

    .EXAMPLE
        .\Find-SITs-SPOLists.ps1

        Prepare required modules, sign in if prompted, then scan using the configuration below.

    .EXAMPLE
        .\Find-SITs-SPOLists.ps1 -ModuleAuth app -ComplianceOrganization 'contoso.onmicrosoft.com'

        Connect Exchange Online and Security & Compliance with the configured PnP app and certificate.

    .EXAMPLE
        .\Find-SITs-SPOLists.ps1 -ClassificationNames 'AXP U.S SSN','India Voter Id Card' -Verbose

        Limit classification to selected tenant SITs. Names must match the tenant's SIT catalogue.

    .EXAMPLE
        .\Find-SITs-SPOLists.ps1 -SiteList @(
            'https://contoso.sharepoint.com/sites/Finance',
            'https://contoso.sharepoint.com/sites/HumanResources'
        )

        Scan only the supplied site URLs, without enumerating all sites in the tenant.

    .NOTES
        File Name      : Find-SITs-SPOLists.ps1
        Author         : Mike Lee
        Date           : 12/10/26
        Prerequisite   : PowerShell 7, Entra app registration with certificate authentication
                         for SharePoint, and Security & Compliance access in the SAME tenant.
                         PnP.PowerShell and ExchangeOnlineManagement are installed as needed.
                         Installing modules requires Install-Module and access to PSGallery.
        
        Required Permissions:
        - SharePoint read access to target sites/lists (e.g. Sites.Read.All).
        - Tenant site enumeration requires additional tenant-admin API permissions.
          Use a site URL file when the app cannot enumerate tenant sites.
        - Security & Compliance RBAC permission to run Test-DataClassification.
        
        Configuration:
        Before running, update the USER CONFIGURATION section with:
        - App ID from your Entra App Registration
        - Tenant ID
        - Certificate thumbprint
        - Tenant admin URL (e.g. https://contoso-admin.sharepoint.com) — required for full tenant scan
        - Optional SiteList array and/or input file containing site URLs, or leave both empty for a full tenant scan
        - List exclusions (default: 'Preservation Hold Settings', 'Composed Looks')
        - Throttling delay values if needed
        
        Throttling Protection:
        - DelayBetweenLists: 500ms (default)
        - DelayBetweenSites: 1000ms (default)
        - MaxRetryAttempts: 5
        - BaseRetryDelay: 5000ms with exponential backoff
        
        Logging:
        Reports and log use a unique timestamped prefix in ReportDirectory.
        Large items are not truncated or split; classification failures are reported as errors.
        Serial classification requests include a configurable delay to reduce throttling.
        
    .LINK
        https://pnp.github.io/powershell/
        https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/test-dataclassification

    .OUTPUTS
        Find_SITs_SPOLists_[timestamp]_Findings.csv, _Coverage.csv, _Errors.csv, and .log.
    #>

# =================================================================================================
# USER CONFIGURATION - Update the variables in this section
# =================================================================================================

#region USER CONFIGURATION
# --- Script Parameters ---
[CmdletBinding()]
param(
    [string[]]$ClassificationNames,
    [string]$ReportDirectory = $env:TEMP,
    [string[]]$SiteList,
    [string]$SiteListPath = '',
    [ValidateSet('app', 'user')]
    [string]$ModuleAuth = 'user',
    [string]$ComplianceOrganization = 'contoso.onmicrosoft.com'
)

# --- Tenant and App Registration Details ---
$appID = "1e488dc4-1977-48ef-8d4d-9856f4e045361"                 # This is your Entra App ID
$tenant = "9cfc42cb-51da-4055-87e9-b20a170b6ba31"                # This is your Tenant ID
$thumbprint = "216f5dd7327719bc8cf15ff3c077adf59ace0c231"        # This is certificate thumbprint
$tenantAdminUrl = "https://contoso-admin.sharepoint.com"        # Tenant admin URL (required for full tenant scan)

# --- Site Input ---
# Leave SiteList and SiteListPath empty to scan all eligible tenant sites.
# Direct list example:
# $SiteList = @(
#     'https://contoso.sharepoint.com/sites/Finance',
#     'https://contoso.sharepoint.com/sites/HumanResources'
# )

# --- Lists to Ignore ---
$ignoreListNames = @(
    'appdata', 
    'SharePointHomeOrgLinks', 
    'Web Template Extensions', 
    'Preservation Hold Settings', 
    'Composed Looks', 
    'User Information List', 
    'TaxonomyHiddenList',
    'MicroFeed',
    'Project Policy Item List',
    'Content type publishing error log',
    'MicroFeed'
    ) # Other hidden lists are included.

# --- Logging Configuration ---
$ErrorActionPreference = 'Stop'
$null = New-Item -ItemType Directory -Path $ReportDirectory -Force
$date = Get-Date -Format "yyyy-MM-dd_HH-mm-ss-fff"
$reportPrefix = Join-Path $ReportDirectory "Find_SITs_SPOLists_$($date)_$([guid]::NewGuid().ToString('N').Substring(0, 8))"
$script:LogFilePath = "$reportPrefix.log"
$script:EnableLogging = $true

# --- Throttling Protection Settings ---
$DelayBetweenLists = 500        # Milliseconds delay between processing each list (default: 500ms)
$DelayBetweenSites = 1000       # Milliseconds delay between processing each site (default: 1000ms)
$MaxRetryAttempts = 5           # Maximum number of retry attempts for throttled requests
$BaseRetryDelay = 5000          # Base delay in milliseconds for exponential backoff (default: 5 seconds)
$DelayBetweenItems = 250       # Delay between classification requests
$PageSize = 200                # Retrieve item IDs in bounded pages

# =================================================================================================
# END OF USER CONFIGURATION
# =================================================================================================
#endregion USER CONFIGURATION

#region LOGGING FUNCTIONS
# =====================================================================================
# Logging functionality to capture console output to file
# =====================================================================================

function Write-Log {
    param(
        [Parameter(Mandatory)]
        [string]$Message,
        
        [Parameter()]
        [ValidateSet('INFO', 'WARNING', 'ERROR', 'VERBOSE', 'SUCCESS')]
        [string]$Level = 'INFO',
        
        [Parameter()]
        [string]$LogFile = $script:LogFilePath
    )
    
    if (-not $script:EnableLogging -or [string]::IsNullOrEmpty($LogFile)) {
        return
    }
    
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logEntry = "[$timestamp] [$Level] $Message"
    
    try {
        Add-Content -Path $LogFile -Value $logEntry -Encoding UTF8
    }
    catch {
        # If logging fails, don't break the script
        Write-Warning "Failed to write to log file: $($_.Exception.Message)"
    }
}

function Write-VerboseAndLog {
    param([string]$Message)
    Write-Verbose $Message
    Write-Log -Message $Message -Level 'VERBOSE'
}

function Write-WarningAndLog {
    param([string]$Message)
    Write-Warning $Message
    Write-Log -Message $Message -Level 'WARNING'
}

function Write-HostAndLog {
    param(
        [string]$Object,
        [string]$ForegroundColor,
        [switch]$NoNewline
    )
    
    if ($ForegroundColor) {
        if ($NoNewline) {
            Write-Host $Object -ForegroundColor $ForegroundColor -NoNewline
        }
        else {
            Write-Host $Object -ForegroundColor $ForegroundColor
        }
    }
    else {
        if ($NoNewline) {
            Write-Host $Object -NoNewline
        }
        else {
            Write-Host $Object
        }
    }
    
    # Only log if the message is not empty
    if (-not [string]::IsNullOrWhiteSpace($Object)) {
        # Determine log level based on color
        $logLevel = switch ($ForegroundColor) {
            'Red' { 'WARNING' }  # Red items are findings, not errors (locked items found)
            'Yellow' { 'WARNING' }
            'Green' { 'SUCCESS' }
            default { 'INFO' }
        }
        
        Write-Log -Message $Object -Level $logLevel
    }
}

#endregion LOGGING FUNCTIONS

#region THROTTLING FUNCTIONS
# =====================================================================================
# Throttling protection functionality to handle SharePoint Online throttling
# =====================================================================================

function Invoke-WithThrottlingRetry {
    <#
    .SYNOPSIS
    Executes a script block with automatic retry logic for throttling (429/503 responses)
    
    .DESCRIPTION
    This function implements the Microsoft recommended approach for handling SharePoint
    throttling by honoring Retry-After headers and using exponential backoff.
    
    .PARAMETER ScriptBlock
    The script block to execute
    
    .PARAMETER MaxRetries
    Maximum number of retry attempts (default: from configuration)
    
    .PARAMETER Description
    Description of the operation being performed (for logging)
    #>
    param(
        [Parameter(Mandatory)]
        [ScriptBlock]$ScriptBlock,
        
        [Parameter()]
        [int]$MaxRetries = $script:MaxRetryAttempts,
        
        [Parameter()]
        [string]$Description = "Operation"
    )
    
    $attempt = 0
    $success = $false
    $result = $null
    
    while (-not $success -and $attempt -lt $MaxRetries) {
        $attempt++
        
        try {
            $result = & $ScriptBlock
            $success = $true
        }
        catch {
            $statusCode = $null
            $retryAfter = $null
            
            # Try to extract status code from different exception types
            if ($_.Exception.Response) {
                $statusCode = [int]$_.Exception.Response.StatusCode
                
                # Try to get Retry-After header
                if ($_.Exception.Response.Headers) {
                    $retryAfterHeader = $_.Exception.Response.Headers["Retry-After"]
                    if ($retryAfterHeader) {
                        $retryAfter = [int]$retryAfterHeader
                    }
                }
            }
            elseif ($_.Exception.Message -match "429|503") {
                # Try to extract from error message
                if ($_.Exception.Message -match "429") {
                    $statusCode = 429
                }
                elseif ($_.Exception.Message -match "503") {
                    $statusCode = 503
                }
            }
            
            # Check if this is a throttling error (429 or 503)
            if ($statusCode -eq 429 -or $statusCode -eq 503) {
                if ($attempt -lt $MaxRetries) {
                    # Calculate delay: use Retry-After if available, otherwise exponential backoff
                    $delaySeconds = if ($retryAfter) {
                        $retryAfter
                    }
                    else {
                        # Exponential backoff: BaseDelay * 2^(attempt-1)
                        ($script:BaseRetryDelay / 1000) * [Math]::Pow(2, $attempt - 1)
                    }
                    
                    Write-WarningAndLog "$Description - Throttled (HTTP $statusCode). Waiting $delaySeconds seconds before retry $attempt of $MaxRetries..."
                    Start-Sleep -Seconds $delaySeconds
                }
                else {
                    Write-HostAndLog "✗ $Description - Max retry attempts reached after throttling" -ForegroundColor Red
                    throw
                }
            }
            else {
                # Non-throttling error, don't retry
                throw
            }
        }
    }
    
    return $result
}

function Start-ThrottleDelay {
    <#
    .SYNOPSIS
    Introduces a delay to avoid overwhelming SharePoint with requests
    
    .PARAMETER DelayMilliseconds
    The delay in milliseconds
    
    .PARAMETER Description
    Description of what we're delaying (for verbose logging)
    #>
    param(
        [Parameter(Mandatory)]
        [int]$DelayMilliseconds,
        
        [Parameter()]
        [string]$Description = "throttle protection"
    )
    
    if ($DelayMilliseconds -gt 0) {
        Write-VerboseAndLog "Applying $DelayMilliseconds ms delay for $Description"
        Start-Sleep -Milliseconds $DelayMilliseconds
    }
}

#endregion THROTTLING FUNCTIONS

#region REPORT INITIALIZATION

function New-Report {
    param([string]$Path, [string[]]$Columns)

    $header = [ordered]@{}
    foreach ($column in $Columns) { $header[$column] = $null }
    ([pscustomobject]$header | ConvertTo-Csv -NoTypeInformation)[0] |
        Set-Content -LiteralPath $Path -Encoding utf8
}

$findingsPath = "${reportPrefix}_Findings.csv"
$coveragePath = "${reportPrefix}_Coverage.csv"
$errorsPath = "${reportPrefix}_Errors.csv"
New-Report $findingsPath @('SiteUrl', 'WebUrl', 'ListTitle', 'ListId', 'ItemId', 'ItemUrl',
    'FieldsScanned', 'SITName', 'SITId', 'Count', 'Confidence', 'ClassificationResultJson')
New-Report $coveragePath @('SiteUrl', 'WebUrl', 'ListTitle', 'ListId', 'Hidden', 'Status',
    'ItemsRead', 'ItemsClassified', 'ItemsWithoutText', 'MatchingItems', 'Findings', 'ItemErrors', 'SITsFound', 'SkippedFields')
New-Report $errorsPath @('Time', 'Scope', 'SiteUrl', 'WebUrl', 'ListTitle', 'ItemId', 'Message')
$script:ScanErrors = 0
#endregion REPORT INITIALIZATION

#region SCAN HELPERS

function Write-ScanError {
    param([string]$Scope, [string]$SiteUrl, [string]$WebUrl, [string]$ListTitle,
        [string]$ItemId, [string]$Message)

    $script:ScanErrors++
    [pscustomobject][ordered]@{
        Time = (Get-Date).ToString('o'); Scope = $Scope; SiteUrl = $SiteUrl
        WebUrl = $WebUrl; ListTitle = $ListTitle; ItemId = $ItemId; Message = $Message
    } | Export-Csv -LiteralPath $errorsPath -Append -NoTypeInformation -Encoding utf8
    Write-WarningAndLog "$Scope failure [$WebUrl / $ListTitle / $ItemId]: $Message"
}

function Connect-ScanSite {
    param([string]$Url)

    Invoke-WithThrottlingRetry -Description "Connect to $Url" -ScriptBlock {
        Connect-PnPOnline -Url $Url -ClientId $appID -Thumbprint $thumbprint -Tenant $tenant `
            -ReturnConnection -ErrorAction Stop
    }
}

function Get-ResultProperty {
    param($Result, [string[]]$Names)

    foreach ($name in $Names) {
        if ($Result -is [System.Collections.IDictionary]) {
            if ($Result.Contains($name) -and $null -ne $Result[$name]) {
                return $Result[$name]
            }
        }
        elseif ($null -ne $Result.PSObject.Properties[$name] -and $null -ne $Result.$name) {
            return $Result.$name
        }
    }
    # Service versions can expose different result properties; retain every property in JSON.
    return $null
}

function Import-RequiredModule {
    param([string]$Name)

    if (-not (Get-Module -ListAvailable -Name $Name -ErrorAction Stop)) {
        Write-HostAndLog "Installing missing module '$Name' from PSGallery for the current user..." -ForegroundColor Cyan
        Install-Module -Name $Name -Repository PSGallery -Scope CurrentUser -Force -ErrorAction Stop
    }
    Write-VerboseAndLog "Importing module '$Name'"
    Import-Module -Name $Name -Global -ErrorAction Stop
}

function Get-VerifiedClassificationCommand {
    param([string]$TenantId, [string]$RequiredAppId)

    $expectedTenant = [guid]::Empty
    if (-not [guid]::TryParse($TenantId, [ref]$expectedTenant) -or $expectedTenant -eq [guid]::Empty) {
        throw 'The configured SharePoint tenant must be a non-empty tenant ID GUID.'
    }

    $commands = @(Get-Command Test-DataClassification -All -ErrorAction SilentlyContinue)
    if ($commands.Count -eq 0) {
        throw 'Test-DataClassification is unavailable. Verify Security & Compliance RBAC permissions.'
    }
    $connections = @(Get-ConnectionInformation -ErrorAction Stop)
    foreach ($command in $commands) {
        if ([string]::IsNullOrWhiteSpace($command.ModuleName)) { continue }
        $matchingConnections = @($connections | Where-Object {
            $_.IsEopSession -eq $true -and $_.State -eq 'Connected' -and
            ([string]::IsNullOrWhiteSpace($RequiredAppId) -or
                ($_.CertificateAuthentication -eq $true -and [string]$_.AppId -eq $RequiredAppId)) -and
            -not [string]::IsNullOrWhiteSpace([string]$_.ModuleName) -and
            [System.IO.Path]::GetFileName(([string]$_.ModuleName).TrimEnd('\', '/')) -eq $command.ModuleName
        })
        if ($matchingConnections.Count -ne 1) { continue }
        $connectionTenant = [guid]::Empty
        if ([guid]::TryParse([string]$matchingConnections[0].TenantID, [ref]$connectionTenant) -and
            $connectionTenant -eq $expectedTenant) {
            return $command
        }
    }
    throw "Cannot verify that Test-DataClassification belongs to a connected Security & Compliance REST session for tenant '$TenantId'. Connect to the correct tenant in a fresh PowerShell session and retry."
}
#endregion SCAN HELPERS

#region LIST SCAN ENGINE

function Invoke-ListScan {
    param([string]$SiteUrl, [string]$WebUrl, $List, $Connection)

    $listTimer = [System.Diagnostics.Stopwatch]::StartNew()
    $processedItems = 0
    $itemTotal = if ($null -ne $List.ItemCount) { "$($List.ItemCount)" } else { 'unknown' }
    $sitsFound = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    Write-HostAndLog "  List: $($List.Title)" -ForegroundColor Cyan
    $coverage = [pscustomobject][ordered]@{
        SiteUrl = $SiteUrl; WebUrl = $WebUrl; ListTitle = $List.Title
        ListId = [string]$List.Id; Hidden = $List.Hidden; Status = 'Complete'
        ItemsRead = 0; ItemsClassified = 0; ItemsWithoutText = 0
        MatchingItems = 0; Findings = 0; ItemErrors = 0; SITsFound = ''; SkippedFields = ''
    }
    try {
        Write-Progress -Id 1 -Activity "Scanning list: $($List.Title)" -Status 'Reading fields'
        $contentTypes = @('Text', 'Note', 'Choice', 'MultiChoice', 'Number', 'Currency',
            'DateTime', 'Boolean', 'URL', 'User', 'UserMulti', 'Lookup', 'LookupMulti',
            'TaxonomyFieldType', 'TaxonomyFieldTypeMulti', 'Calculated', 'Geolocation', 'Facilities')
        $technicalFieldNames = @('ID', 'ContentType', 'Attachments', 'Edit', 'LinkTitleNoMenu',
            'LinkTitle', 'DocIcon', '_IsRecord', 'fAllDayEvent', 'fRecurrence', 'FreeBusy', 'Overbook')
        $visibleFields = @(Invoke-WithThrottlingRetry -Description "Read fields in $($List.Title)" -ScriptBlock {
            Get-PnPField -List $List.Id -Includes SchemaXml -Connection $Connection -ErrorAction Stop |
                Where-Object { -not $_.Hidden }
        })
        $excludedFields = @($visibleFields | Where-Object { $_.InternalName -in $technicalFieldNames })
        if ($excludedFields.Count -gt 0) {
            Write-VerboseAndLog "[$($List.Title)] Intentionally excluded technical fields: $(($excludedFields.InternalName) -join '; ')"
        }
        $visibleFields = @($visibleFields | Where-Object { $_.InternalName -notin $technicalFieldNames })
        $fields = @($visibleFields | Where-Object { $_.TypeAsString -in $contentTypes })
        $skippedFields = @($visibleFields | Where-Object { $_.TypeAsString -notin $contentTypes } |
            ForEach-Object { "$($_.InternalName) ($($_.TypeAsString))" })
        if ($skippedFields.Count -gt 0) {
            $coverage.SkippedFields = $skippedFields -join '; '
            Write-ScanError -Scope FieldCoverage -SiteUrl $SiteUrl -WebUrl $WebUrl `
                -ListTitle $List.Title -Message "Unsupported non-hidden fields were not scanned: $($coverage.SkippedFields)"
        }
        $lastId = 0
        do {
            # ID keyset paging makes each page independently retryable without duplicating findings.
            Write-Progress -Id 1 -Activity "Scanning list: $($List.Title)" -Status "Reading page after ID $lastId | Processed: $processedItems | Matches: $($coverage.MatchingItems)"
            Write-VerboseAndLog "[$($List.Title)] Reading item page after ID $lastId; processed=$processedItems; elapsed=$($listTimer.Elapsed.ToString('c'))"
            $query = "<View Scope='RecursiveAll'><Query><Where><Gt><FieldRef Name='ID'/><Value Type='Counter'>$lastId</Value></Gt></Where><OrderBy><FieldRef Name='ID' Ascending='TRUE'/></OrderBy></Query><ViewFields><FieldRef Name='ID'/><FieldRef Name='FSObjType'/></ViewFields><RowLimit Paged='TRUE'>$PageSize</RowLimit></View>"
            $page = @(Invoke-WithThrottlingRetry -Description "Read item IDs in $($List.Title)" -ScriptBlock {
                Get-PnPListItem -List $List.Id -Query $query -Connection $Connection -ErrorAction Stop
            })
            foreach ($stub in $page) {
                if ([int]$stub.Id -le $lastId) { throw 'Item paging did not advance; scan stopped to prevent duplicate results.' }
                $lastId = [int]$stub.Id
                if ([int]$stub.FieldValues['FSObjType'] -eq 1) { continue }
                $coverage.ItemsRead++
                $itemStatus = 'Failed'
                $itemPosition = "$($processedItems + 1) of $itemTotal (ID $lastId)"
                Write-HostAndLog ("    Working on item {0} | Matching: {1} | Elapsed: {2:N1}s" -f `
                    $itemPosition, $coverage.MatchingItems, $listTimer.Elapsed.TotalSeconds) -ForegroundColor Gray
                Write-Progress -Id 1 -Activity "Scanning list: $($List.Title)" -Status "Reading item $itemPosition | Matches: $($coverage.MatchingItems)"
                Write-VerboseAndLog "[$($List.Title)] Reading item ID $lastId; processed=$processedItems; elapsed=$($listTimer.Elapsed.ToString('c'))"
                try {
                    # By-ID retrieval avoids silently omitting columns at the lookup-column threshold.
                    $item = Invoke-WithThrottlingRetry -Description "Read item $lastId" -ScriptBlock {
                        Get-PnPListItem -List $List.Id -Id $lastId -Connection $Connection -ErrorAction Stop
                    }
                    $displayValues = Invoke-WithThrottlingRetry -Description "Read item $lastId display values" -ScriptBlock {
                        Get-PnPProperty -ClientObject $item -Property FieldValuesAsText `
                            -Connection $Connection -ErrorAction Stop
                    }
                    $parts = [System.Collections.Generic.List[string]]::new()
                    $fieldNames = [System.Collections.Generic.List[string]]::new()
                    foreach ($field in $fields) {
                        if (-not $displayValues.FieldValues.ContainsKey($field.InternalName)) {
                            throw "Display value unavailable for column '$($field.InternalName)'; item cannot be completely classified."
                        }
                        $value = [string]$displayValues.FieldValues[$field.InternalName]
                        if ($field.TypeAsString -eq 'Note' -and
                            ([xml]$field.SchemaXml).Field.RichText -eq 'TRUE') {
                            $value = [System.Net.WebUtility]::HtmlDecode(($value -replace '<[^>]*>', ' '))
                        }
                        if (-not [string]::IsNullOrWhiteSpace($value)) {
                            $parts.Add("$($field.Title): $value")
                            $fieldNames.Add($field.InternalName)
                        }
                    }
                    if ($parts.Count -eq 0) {
                        $coverage.ItemsWithoutText++
                        $itemStatus = 'NoText'
                        continue
                    }
                    $classifyParameters = @{ TextToClassify = $parts -join "`n"; ErrorAction = 'Stop' }
                    if ($ClassificationNames.Count -gt 0) {
                        $classifyParameters.ClassificationNames = $ClassificationNames
                    }
                    Write-Progress -Id 1 -Activity "Scanning list: $($List.Title)" -Status "Classifying item $itemPosition | Matches: $($coverage.MatchingItems)"
                    Write-VerboseAndLog "[$($List.Title)] Classifying item ID $lastId; processed=$processedItems; elapsed=$($listTimer.Elapsed.ToString('c'))"
                    try {
                        $response = @(Invoke-WithThrottlingRetry -Description "Classify item $lastId" -ScriptBlock {
                            & $script:ClassificationCommand @classifyParameters
                        })
                    }
                    finally {
                        Start-ThrottleDelay -DelayMilliseconds $DelayBetweenItems -Description 'between classifications'
                    }
                    if ($response.Count -ne 1 -or $null -eq $response[0] -or
                        $null -eq $response[0].PSObject.Properties['ClassificationResults']) {
                        throw 'Unexpected Test-DataClassification response: ClassificationResults was not returned.'
                    }
                    $matches = @($response[0].ClassificationResults | Where-Object { $null -ne $_ })
                    $coverage.ItemsClassified++
                    if ($matches.Count -gt 0) { $coverage.MatchingItems++ }
                    foreach ($match in $matches) {
                        $sitName = Get-ResultProperty $match @('ClassificationName', 'Name')
                        $sitId = Get-ResultProperty $match @('ClassificationId', 'Id', 'Identity')
                        if (-not [string]::IsNullOrWhiteSpace($sitName)) {
                            $null = $sitsFound.Add([string]$sitName)
                        }
                        elseif (-not [string]::IsNullOrWhiteSpace($sitId)) {
                            $null = $sitsFound.Add("SIT ID: $sitId")
                        }
                        else {
                            Write-WarningAndLog "No SIT name or ID was returned for item $lastId in '$($List.Title)'; see ClassificationResultJson."
                        }
                        [pscustomobject][ordered]@{
                            SiteUrl = $SiteUrl; WebUrl = $WebUrl; ListTitle = $List.Title
                            ListId = [string]$List.Id; ItemId = $lastId
                            ItemUrl = "$($WebUrl.TrimEnd('/'))/_layouts/15/listform.aspx?PageType=4&ListId=$($List.Id)&ID=$lastId"
                            FieldsScanned = $fieldNames -join '; '
                            SITName = $sitName
                            SITId = $sitId
                            Count = Get-ResultProperty $match @('Count')
                            Confidence = Get-ResultProperty $match @('ConfidenceLevel', 'Confidence')
                            ClassificationResultJson = ConvertTo-Json -InputObject $match -Depth 100 -Compress
                        } | Export-Csv -LiteralPath $findingsPath -Append -NoTypeInformation -Encoding utf8
                        $coverage.Findings++
                    }
                    $itemStatus = 'Complete'
                }
                catch {
                    $coverage.ItemErrors++
                    Write-ScanError -Scope Item -SiteUrl $SiteUrl -WebUrl $WebUrl `
                        -ListTitle $List.Title -ItemId $lastId -Message $_.Exception.Message
                }
                finally {
                    $processedItems++
                    Write-VerboseAndLog "[$($List.Title)] Item ID ${lastId}: $itemStatus; processed=$processedItems; matching=$($coverage.MatchingItems); elapsed=$($listTimer.Elapsed.ToString('c'))"
                }
            }
        } while ($page.Count -gt 0)
        if ($coverage.ItemErrors -gt 0 -and $skippedFields.Count -gt 0) {
            $coverage.Status = 'CompleteWithItemErrorsAndSkippedFields'
        }
        elseif ($coverage.ItemErrors -gt 0) { $coverage.Status = 'CompleteWithItemErrors' }
        elseif ($skippedFields.Count -gt 0) { $coverage.Status = 'CompleteWithSkippedFields' }
    }
    catch {
        $coverage.Status = 'Failed'
        Write-ScanError -Scope List -SiteUrl $SiteUrl -WebUrl $WebUrl `
            -ListTitle $List.Title -Message $_.Exception.Message
    }
    finally {
        Write-Progress -Id 1 -Activity "Scanning list: $($List.Title)" -Completed
    }
    $listTimer.Stop()
    $coverage.SITsFound = ($sitsFound | Sort-Object) -join '; '
    $coverage | Export-Csv -LiteralPath $coveragePath -Append -NoTypeInformation -Encoding utf8
    $summaryColor = if ($coverage.Status -ne 'Complete') { 'Yellow' } elseif ($coverage.Findings -gt 0) { 'Yellow' } else { 'Gray' }
    Write-HostAndLog ("    {0} | Items: {1} | Matching: {2} | Findings: {3} | Time: {4:N1}s" -f `
        $coverage.Status, $coverage.ItemsRead, $coverage.MatchingItems, $coverage.Findings, $listTimer.Elapsed.TotalSeconds) -ForegroundColor $summaryColor
}
#endregion LIST SCAN ENGINE

#region PREREQUISITES AND COMPLIANCE CONNECTION

Write-HostAndLog '============================================================' -ForegroundColor Cyan
Write-HostAndLog '  SHAREPOINT LIST SENSITIVE INFORMATION SCAN' -ForegroundColor Cyan
Write-HostAndLog '  Read-only | List item text only' -ForegroundColor Cyan
Write-HostAndLog '============================================================' -ForegroundColor Cyan
Write-HostAndLog "Report prefix: $reportPrefix" -ForegroundColor Gray
try {
    Import-RequiredModule -Name PnP.PowerShell
    Import-RequiredModule -Name ExchangeOnlineManagement
    if (-not (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue)) {
        throw 'Get-ConnectionInformation is unavailable. ExchangeOnlineManagement 3.0 or later is required to verify the classification tenant.'
    }
    if ($ModuleAuth -eq 'app') {
        if ($ComplianceOrganization -notmatch '^[a-zA-Z0-9][a-zA-Z0-9-]*\.onmicrosoft\.com$') {
            throw 'App authentication requires ComplianceOrganization set to the tenant primary domain (for example, contoso.onmicrosoft.com).'
        }
        $appConnectionParameters = @{
            AppId = $appID
            CertificateThumbprint = $thumbprint
            Organization = $ComplianceOrganization
            ShowBanner = $false
            ErrorAction = 'Stop'
        }
        Write-HostAndLog "Connecting to Exchange Online and Security & Compliance using app $appID..." -ForegroundColor Cyan
        Connect-ExchangeOnline @appConnectionParameters
        Connect-IPPSSession @appConnectionParameters
        $script:ClassificationCommand = Get-VerifiedClassificationCommand -TenantId $tenant -RequiredAppId $appID
    }
    else {
        if (-not (Get-Command Test-DataClassification -ErrorAction SilentlyContinue)) {
            Write-HostAndLog "Connecting to Security & Compliance PowerShell. Sign in to the SharePoint tenant ($tenant) when prompted..." -ForegroundColor Cyan
            Connect-IPPSSession -ShowBanner:$false -ErrorAction Stop
        }
        $script:ClassificationCommand = Get-VerifiedClassificationCommand -TenantId $tenant
    }
    Write-HostAndLog "Verified Security & Compliance connection for tenant $tenant." -ForegroundColor Gray
}
catch {
    Write-ScanError -Scope Prerequisite -Message $_.Exception.Message
    throw "Unable to prepare modules or the Security & Compliance session. No sites were scanned. $($_.Exception.Message)"
}
#endregion PREREQUISITES AND COMPLIANCE CONNECTION

#region SITE DISCOVERY AND SCOPE BUILD

try {
    $explicitSiteUrls = [System.Collections.Generic.List[string]]::new()
    foreach ($url in @($SiteList)) {
        if (-not [string]::IsNullOrWhiteSpace($url)) {
            $explicitSiteUrls.Add($url.Trim())
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($SiteListPath)) {
        $fileUrlCount = 0
        foreach ($url in (Get-Content -LiteralPath $SiteListPath -ErrorAction Stop)) {
            if (-not [string]::IsNullOrWhiteSpace($url)) {
                $explicitSiteUrls.Add($url.Trim())
                $fileUrlCount++
            }
        }
        if ($fileUrlCount -eq 0) {
            throw "Site list file '$SiteListPath' contains no site URLs; no scan was performed."
        }
    }
    if ($null -ne $SiteList -and $SiteList.Count -gt 0 -and
        @($SiteList | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -eq 0) {
        throw 'SiteList contains no site URLs; no scan was performed.'
    }

    if ($explicitSiteUrls.Count -gt 0) {
        $siteUrls = @($explicitSiteUrls |
            Where-Object { -not [string]::IsNullOrWhiteSpace($_) } |
            ForEach-Object {
                $candidate = [uri]$null
                if (-not [uri]::TryCreate($_, [UriKind]::Absolute, [ref]$candidate) -or
                    $candidate.Scheme -ne 'https') {
                    throw "Invalid site URL '$_'. Site URLs must be absolute HTTPS URLs."
                }
                $candidate.AbsoluteUri.TrimEnd('/')
            } |
            Sort-Object -Unique)
        Write-HostAndLog "Using $($siteUrls.Count) explicitly supplied site URL(s)." -ForegroundColor Cyan
    }
    else {
        Write-HostAndLog 'No site list was supplied; enumerating all eligible tenant sites.' -ForegroundColor Cyan
        $adminConnection = Connect-ScanSite $tenantAdminUrl
        $siteUrls = @(Invoke-WithThrottlingRetry -Description 'Enumerate tenant sites' -ScriptBlock {
            Get-PnPTenantSite -Detailed -IncludeOneDriveSites:$false -Connection $adminConnection -ErrorAction Stop |
                ForEach-Object {
                    $site = $_
                    foreach ($property in @('Url', 'Template', 'Status', 'ArchiveStatus')) {
                        if ([string]::IsNullOrWhiteSpace([string]$site.$property)) {
                            throw "Tenant site discovery returned a site with missing '$property'; scan scope cannot be verified."
                        }
                    }
                    if ($site.Template -notmatch 'SRCHCEN|MYSITE|APPCATALOG|PWS|POINTPUBLISHINGTOPIC|SPSMSITEHOST|EHS|REVIEWCTR|TENANTADMIN' -and
                        $site.Status -eq 'Active' -and $site.ArchiveStatus -eq 'NotArchived' -and
                        $site.Template -notlike '*Redirect*') {
                        $site.Url
                    }
                }
        })
    }
    if ($siteUrls.Count -eq 0) { throw 'No site URLs were found; no scan was performed.' }
}
catch {
    Write-ScanError -Scope Discovery -Message $_.Exception.Message
    throw
}
#endregion SITE DISCOVERY AND SCOPE BUILD

#region TENANT SCAN EXECUTION

$visitedWebs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
$siteNumber = 0
foreach ($siteUrl in $siteUrls) {
    $siteNumber++
    Write-Host ''
    Write-HostAndLog "SITE $siteNumber of $($siteUrls.Count): $siteUrl" -ForegroundColor Cyan
    try {
        $siteConnection = Connect-ScanSite $siteUrl
        $webUrls = @($siteUrl)
        try {
            $webUrls += @(Invoke-WithThrottlingRetry -Description "Enumerate subsites in $siteUrl" -ScriptBlock {
                Get-PnPSubWeb -Recurse -Includes Url -Connection $siteConnection -ErrorAction Stop |
                    Select-Object -ExpandProperty Url
            })
        }
        catch {
            Write-ScanError -Scope SubsiteDiscovery -SiteUrl $siteUrl -WebUrl $siteUrl -Message $_.Exception.Message
        }
        foreach ($webUrl in $webUrls) {
            if (-not $visitedWebs.Add($webUrl.TrimEnd('/'))) { continue }
            try {
                if ($webUrl.TrimEnd('/') -ne $siteUrl.TrimEnd('/')) {
                    Write-HostAndLog "  Subsite: $webUrl" -ForegroundColor DarkCyan
                }
                $connection = if ($webUrl -eq $siteUrl) { $siteConnection } else { Connect-ScanSite $webUrl }
                $lists = @(Invoke-WithThrottlingRetry -Description "Enumerate lists in $webUrl" -ScriptBlock {
                    Get-PnPList -Includes BaseType,Hidden,ItemCount -Connection $connection -ErrorAction Stop |
                        Where-Object { [string]$_.BaseType -ne 'DocumentLibrary' -and $_.Title -notin $ignoreListNames }
                })
                foreach ($list in $lists) {
                    Invoke-ListScan -SiteUrl $siteUrl -WebUrl $webUrl -List $list -Connection $connection
                    Start-ThrottleDelay -DelayMilliseconds $DelayBetweenLists -Description 'between lists'
                }
            }
            catch {
                Write-ScanError -Scope Web -SiteUrl $siteUrl -WebUrl $webUrl -Message $_.Exception.Message
            }
        }
    }
    catch {
        Write-ScanError -Scope Site -SiteUrl $siteUrl -WebUrl $siteUrl -Message $_.Exception.Message
    }
    Start-ThrottleDelay -DelayMilliseconds $DelayBetweenSites -Description 'between sites'
}
#endregion TENANT SCAN EXECUTION

#region REPORT OUTPUT AND FINAL STATUS

Write-Host ''
Write-HostAndLog 'SCAN REPORTS' -ForegroundColor Cyan
Write-HostAndLog "  Findings : $findingsPath" -ForegroundColor Gray
Write-HostAndLog "  Coverage : $coveragePath" -ForegroundColor Gray
Write-HostAndLog "  Errors   : $errorsPath" -ForegroundColor Gray
Write-HostAndLog "  Log      : $script:LogFilePath" -ForegroundColor Gray
if ($script:ScanErrors -gt 0) {
    throw "Scan INCOMPLETE: $script:ScanErrors error(s). Review the errors and coverage reports; missing findings do not establish that an item is free of sensitive information."
}
Write-HostAndLog 'Scan completed without reported errors.' -ForegroundColor Green
#endregion REPORT OUTPUT AND FINAL STATUS
