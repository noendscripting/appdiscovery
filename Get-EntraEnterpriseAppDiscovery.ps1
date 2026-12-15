<#
DISCLAIMER
    THIS SAMPLE CODE AND ANY RELATED INFORMATION ARE PROVIDED "AS IS" WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESSED OR IMPLIED,
    INCLUDING BUT NOT LIMITED TO THE IMPLIED WARRANTIES OF MERCHANTABILITY AND/OR FITNESS FOR A PARTICULAR PURPOSE.
    We grant You a nonexclusive, royalty-free right to use and modify the Sample Code and to reproduce and distribute the object
    code form of the Sample Code, provided that You agree: (i) to not use Our name, logo, or trademarks to market Your software
    product in which the Sample Code is embedded; (ii) to include a valid copyright notice on Your software product in which the
    Sample Code is embedded; and (iii) to indemnify, hold harmless, and defend Us and Our suppliers from and against any claims
    or lawsuits, including attorneys' fees, that arise or result from the use or distribution of the Sample Code.
    Please note: None of the conditions outlined in the disclaimer above will supersede the terms and conditions contained within
    the Premier Customer Services Description.

    This is a sample script, not a production tool. Review, test and adapt it before using it in your environment.
#>

<#
.SYNOPSIS
    Discovers non-Microsoft Enterprise Applications in a Microsoft Entra ID tenant and reports
    their sign-in method, custom claims and SCIM/provisioning configuration.

.DESCRIPTION
    The script is READ-ONLY. It issues only HTTP GET calls to Microsoft Graph and depends on a
    single module: Microsoft.Graph.Authentication (Connect-MgGraph / Invoke-MgGraphRequest).
    No other Microsoft.Graph.* sub-modules are required, which keeps the install footprint small.

    For every enterprise application (service principal) that is NOT a well-known Microsoft app
    the script collects:

      1. PREFERRED SIGN-IN METHOD
         - Explicit value of servicePrincipal.preferredSingleSignOnMode
           (saml | password | oidc | linked | notSupported).
         - When the value is empty the method is INFERRED (OIDC / OAuth 2.0) from redirect URIs
           of the app registration or reply URLs of the service principal. Inferred values are
           labelled "(inferred)" in the output.
         - SAML details: login URL, reply (ACS) URLs, identifier URIs, relay state and the
           expiry of signing certificates.

      2. CUSTOM CLAIMS, from every place Entra can store them:
         - Claims mapping policies assigned to the service principal. The portal's
           "Attributes & Claims" blade stores its customisations here for SAML/OIDC apps,
           and policies created through Graph/PowerShell also appear here.
         - Token issuance policies assigned to the service principal.
         - Optional claims (idToken / accessToken / saml2Token) on the app registration
           (only available for apps whose registration lives in THIS tenant).
         - groupMembershipClaims and api.acceptMappedClaims on the app registration.

      3. PROVISIONING (SCIM) RULES
         - Synchronization jobs under /servicePrincipals/{id}/synchronization/jobs.
         - For each job: template (templateId "scim" = custom SCIM, anything else = gallery
           connector), schedule state, status and quarantine info.
         - For each job: the synchronization schema, meaning the rules, object mappings,
           scoping filters and attribute mappings.
         - Provisioning SECRETS (tokens / credentials) are NEVER requested.

    Output:
      - EnterpriseApps.json : machine-readable results.
      - EnterpriseApps.html : self-contained, offline report (JSON embedded) with search,
                              filters and per-app tabs. Built from ReportTemplate.html.

.PARAMETER ClientId
    Application (client) ID of YOUR custom app registration used for delegated sign-in
    (see README, "Create the app registration"). The default Microsoft Graph Command Line Tools
    app is NOT used.

.PARAMETER TenantId
    Tenant ID or domain to sign in to (the tenant that hosts the custom app registration).

.PARAMETER OutputPath
    Folder for the generated files. Created if missing. Default: .\output

.PARAMETER IncludeMicrosoftApps
    Also include first-party Microsoft apps (owned by the Microsoft tenants listed in
    $MicrosoftOwnerTenantIds). By default they are skipped.

.PARAMETER IncludeManagedIdentities
    Also include managed identity service principals. By default they are skipped because they
    are not enterprise applications users sign in to.

.PARAMETER SkipProvisioning
    Do not query synchronization (SCIM) jobs. Much faster on large tenants.

.PARAMETER MaxApps
    Stop after N applications. Useful for a quick test run (0 = no limit).

.PARAMETER OpenReport
    Open the HTML report in the default browser when finished.

.EXAMPLE
    .\Get-EntraEnterpriseAppDiscovery.ps1 -ClientId 00000000-0000-0000-0000-000000000000 -TenantId contoso.onmicrosoft.com

.EXAMPLE
    .\Get-EntraEnterpriseAppDiscovery.ps1 -ClientId <app-id> -TenantId <tenant-id> -OutputPath C:\Reports -OpenReport

.EXAMPLE
    .\Get-EntraEnterpriseAppDiscovery.ps1 -ClientId <app-id> -TenantId <tenant-id> -MaxApps 10 -SkipProvisioning

.NOTES
    Delegated access through a custom app registration (Connect-MgGraph -ClientId -TenantId).
    Required delegated permissions on that app (admin consent needed once per tenant):
      Application.Read.All      - service principals and app registrations
      Policy.Read.All           - claims mapping / token issuance policies
      Synchronization.Read.All  - provisioning (SCIM) jobs and schemas
    The signed-in user also needs a directory role such as Global Reader, Application
    Administrator or Cloud Application Administrator.

    Compatible with Windows PowerShell 5.1 and PowerShell 7+.
    Requires Microsoft.Graph.Authentication 2.0 or later (for -OutputType PSObject).
#>

#Requires -Version 5.1

[CmdletBinding()]
param(
    [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$ClientId,
    [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$TenantId,
    [string]$OutputPath = (Join-Path -Path $PSScriptRoot -ChildPath 'output'),
    [switch]$IncludeMicrosoftApps,
    [switch]$IncludeManagedIdentities,
    [switch]$SkipProvisioning,
    [int]$MaxApps = 0,
    [switch]$OpenReport
)

# Fail fast: any unexpected error stops the script. Expected per-app errors are caught explicitly.
$ErrorActionPreference = 'Stop'

# ------------------------------------------------------------------------------------------------
# Configuration
# ------------------------------------------------------------------------------------------------

# Graph scopes the script needs (all read-only).
$RequiredScopes = @('Application.Read.All', 'Policy.Read.All', 'Synchronization.Read.All')

# Tenants that own first-party Microsoft apps.
#   f8cdef31-... = "Microsoft Services" (Office 365, Graph, Azure portal, etc.)
#   72f988bf-... = Microsoft corporate tenant (internal / first-party line-of-business apps)
$MicrosoftOwnerTenantIds = @(
    'f8cdef31-a31e-4b4a-93e4-5f571e91255a',
    '72f988bf-86f1-41af-91ab-2d7cd011db47'
)

# Template file that receives the JSON payload to produce the HTML report.
$TemplatePath = Join-Path -Path $PSScriptRoot -ChildPath 'ReportTemplate.html'

# ------------------------------------------------------------------------------------------------
# Helper functions
# ------------------------------------------------------------------------------------------------

function ConvertTo-IsoString {
    # Windows PowerShell 5.1 serialises DateTime as "\/Date(123)\/" in JSON and PowerShell 7 parses
    # ISO strings into DateTime. Normalise to ISO-8601 text so the JSON is identical on both.
    param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [datetime]) { return $Value.ToUniversalTime().ToString('o') }
    return [string]$Value
}

function Get-ErrorDetail {
    # Flattens an ErrorRecord: Graph error body plus every inner exception. SDK sign-in failures often
    # show an empty message at the top level and carry the real cause (for example an AADSTS code) deeper.
    param([Parameter(Mandatory)]$ErrorRecord)

    $lines = @()
    if ($ErrorRecord.ErrorDetails.Message) { $lines += "Details: $($ErrorRecord.ErrorDetails.Message)" }
    $ex = $ErrorRecord.Exception
    $depth = 0
    while ($ex -and $depth -lt 10) {
        $lines += ("[{0}] {1}" -f $ex.GetType().FullName, $ex.Message)
        $ex = $ex.InnerException
        $depth++
    }
    return ($lines -join [Environment]::NewLine)
}

function Get-ErrorHint {
    # Maps well-known failure text to the most likely fix. Returns $null when nothing matches.
    param([string]$Text)

    switch -Regex ($Text) {
        'AADSTS65001'            { return 'Admin consent is missing. Grant admin consent for the three delegated permissions on the app registration (API permissions).' }
        'AADSTS50011'            { return 'Redirect URI mismatch. Add http://localhost under Mobile and desktop applications on the app registration.' }
        'AADSTS700016'           { return 'Application not found in the tenant. Check -ClientId and that -TenantId is the tenant hosting the app registration.' }
        'AADSTS900023|AADSTS90002' { return 'Tenant not found. Check -TenantId.' }
        'AADSTS50105|AADSTS50020' { return 'The signed-in user is not assigned to / allowed for this app. Sign in with an account from the tenant, or check Assignment required on the enterprise application.' }
        'AADSTS7000218|AADSTS7000215' { return 'Enable Allow public client flows on the app registration (Authentication).' }
        'cancel'                 { return 'The sign-in window was closed or timed out. Run from a standalone PowerShell window and complete the prompt.' }
        '\b403\b|Forbidden|Authorization_RequestDenied|Insufficient privileges' { return 'The user lacks a directory role (for example Global Reader) or admin consent is missing.' }
        '\b401\b|Unauthorized'  { return 'The token was rejected. Sign in again (Disconnect-MgGraph) and confirm the scopes are consented.' }
    }
    return $null
}

function Invoke-GraphWithRetry {
    # Single GET with retry for throttling (429) and transient server errors (5xx).
    # Honors the Retry-After header when present, otherwise uses exponential back-off.
    param(
        [Parameter(Mandatory)][string]$Uri,
        [int]$MaxRetries = 5
    )

    $attempt = 0
    while ($true) {
        try {
            return Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject -ErrorAction Stop
        }
        catch {
            $attempt++
            $status = $null
            if ($_.Exception.Response) { $status = [int]$_.Exception.Response.StatusCode }

            if (($status -in 429, 502, 503, 504) -and ($attempt -le $MaxRetries)) {
                $wait = [math]::Min(60, [math]::Pow(2, $attempt))
                try {
                    # GetValues exists on the header collection types of both PowerShell editions.
                    $retryAfter = @($_.Exception.Response.Headers.GetValues('Retry-After'))[0]
                    $parsed = 0
                    if ([int]::TryParse($retryAfter, [ref]$parsed) -and $parsed -gt 0) { $wait = $parsed }
                }
                catch { }
                Write-Verbose "HTTP $status on $Uri - retry $attempt/$MaxRetries in ${wait}s"
                Start-Sleep -Seconds $wait
                continue
            }

            # Surface the full error (Graph body and inner exceptions) instead of the generic message.
            $detail = Get-ErrorDetail -ErrorRecord $_
            $hint = Get-ErrorHint -Text $detail
            if ($hint) { $detail += "$([Environment]::NewLine)Hint: $hint" }
            if ($status) { throw "HTTP $status for $Uri :$([Environment]::NewLine)$detail" }
            throw "Request failed for $Uri :$([Environment]::NewLine)$detail"
        }
    }
}

function Get-GraphPaged {
    # GET a collection and follow @odata.nextLink until every page is read.
    param([Parameter(Mandatory)][string]$Uri)

    $items = @()
    $next = $Uri
    while ($next) {
        $resp = Invoke-GraphWithRetry -Uri $next
        foreach ($item in @($resp.value)) { $items += $item }
        $next = $resp.'@odata.nextLink'
    }
    return , $items
}

function Get-PolicyAssignmentMap {
    # Builds a lookup: service principal ID -> array of policy summaries, for one policy type
    # (claimsMappingPolicies or tokenIssuancePolicies).
    #
    # It is cheaper to enumerate policies and ask "appliesTo" for each policy than to query
    # every service principal for its policies, because tenants usually have few policies.
    param([Parameter(Mandatory)][ValidateSet('claimsMappingPolicies', 'tokenIssuancePolicies')][string]$PolicyType)

    $map = @{}
    $policies = Get-GraphPaged -Uri "https://graph.microsoft.com/v1.0/policies/$PolicyType"

    foreach ($policy in $policies) {
        # "definition" is an array of JSON *strings*. Parse each so consumers get real objects,
        # and keep the raw text too in case a policy is not valid JSON.
        $parsed = @()
        foreach ($d in @($policy.definition)) {
            try { $parsed += , (ConvertFrom-Json -InputObject $d) } catch { $parsed += , $d }
        }

        $summary = [ordered]@{
            id                     = $policy.id
            displayName            = $policy.displayName
            isOrganizationDefault  = $policy.isOrganizationDefault
            definition             = @($parsed)
            definitionRaw          = @($policy.definition)
        }

        foreach ($target in (Get-GraphPaged -Uri "https://graph.microsoft.com/v1.0/policies/$PolicyType/$($policy.id)/appliesTo")) {
            if (-not $map.ContainsKey($target.id)) { $map[$target.id] = @() }
            $map[$target.id] += $summary
        }
    }
    return $map
}

function Resolve-SignInMethod {
    # Decides the "preferred sign-in method" label for an application.
    # Returns the label, whether it was explicit or inferred, and the evidence used.
    param($ServicePrincipal, $AppRegistration)

    $mode = $ServicePrincipal.preferredSingleSignOnMode

    # 1) Explicit value stored on the service principal.
    switch ($mode) {
        'saml'     { return @{ Method = 'SAML';           Source = 'explicit'; Evidence = 'preferredSingleSignOnMode = saml' } }
        'password' { return @{ Method = 'Password-based'; Source = 'explicit'; Evidence = 'preferredSingleSignOnMode = password' } }
        'oidc'     { return @{ Method = 'OpenID Connect'; Source = 'explicit'; Evidence = 'preferredSingleSignOnMode = oidc' } }
        'linked'   { return @{ Method = 'Linked';         Source = 'explicit'; Evidence = 'preferredSingleSignOnMode = linked' } }
    }

    # 2) Inference. Graph leaves preferredSingleSignOnMode empty for OIDC/OAuth apps registered
    #    via app registrations, so look at redirect URIs.
    $redirects = @()
    if ($AppRegistration) {
        $redirects += @($AppRegistration.web.redirectUris)
        $redirects += @($AppRegistration.spa.redirectUris)
        $redirects += @($AppRegistration.publicClient.redirectUris)
    }
    $redirects = @($redirects | Where-Object { $_ })

    if ($redirects.Count -gt 0) {
        return @{ Method = 'OIDC / OAuth 2.0 (inferred)'; Source = 'inferred'; Evidence = 'App registration has redirect URIs' }
    }
    if (@($ServicePrincipal.replyUrls).Count -gt 0) {
        return @{ Method = 'OIDC / OAuth 2.0 (inferred)'; Source = 'inferred'; Evidence = 'Service principal has reply URLs but no SAML mode' }
    }
    if ($mode -eq 'notSupported') {
        return @{ Method = 'Not supported'; Source = 'explicit'; Evidence = 'preferredSingleSignOnMode = notSupported' }
    }
    return @{ Method = 'None / not determined'; Source = 'inferred'; Evidence = 'No SSO mode, redirect URIs or reply URLs found' }
}

function Get-SigningCertificateSummary {
    # Summarises certificates used for SAML token signing. Only metadata is kept, never key material.
    param($ServicePrincipal)

    $result = @()
    foreach ($kc in @($ServicePrincipal.keyCredentials)) {
        if ($kc.usage -ne 'Sign') { continue }

        $thumb = $null
        try {
            if ($kc.customKeyIdentifier) {
                $thumb = (([Convert]::FromBase64String([string]$kc.customKeyIdentifier)) | ForEach-Object { $_.ToString('X2') }) -join ''
            }
        }
        catch { }

        $end = ConvertTo-IsoString $kc.endDateTime
        $days = $null
        if ($end) { $days = [int][math]::Floor(([datetime]$end).ToUniversalTime().Subtract([datetime]::UtcNow).TotalDays) }

        $result += [ordered]@{
            displayName     = $kc.displayName
            type            = $kc.type
            thumbprint      = $thumb
            startDateTime   = ConvertTo-IsoString $kc.startDateTime
            endDateTime     = $end
            daysUntilExpiry = $days
            isActive        = ($ServicePrincipal.preferredTokenSigningKeyThumbprint -and $thumb -and ($ServicePrincipal.preferredTokenSigningKeyThumbprint -eq $thumb))
        }
    }
    return , @($result)
}

function Get-OptionalClaimsSummary {
    # Reads optional claims from the app registration. Returns the raw object plus a flag that
    # says whether any token type actually has at least one claim configured.
    param($AppRegistration)

    $has = $false
    if ($AppRegistration -and $AppRegistration.optionalClaims) {
        foreach ($tokenType in 'idToken', 'accessToken', 'saml2Token') {
            if (@($AppRegistration.optionalClaims.$tokenType).Count -gt 0) { $has = $true }
        }
    }
    return @{ HasAny = $has; Value = $(if ($AppRegistration) { $AppRegistration.optionalClaims } else { $null }) }
}

function Get-ProvisioningInfo {
    # Reads synchronization (provisioning) jobs and their schema (rules / mappings) for one
    # service principal. SCIM provisioning created from the "Non-gallery" template uses templateId "scim".
    param([Parameter(Mandatory)][string]$ServicePrincipalId)

    $base = "https://graph.microsoft.com/v1.0/servicePrincipals/$ServicePrincipalId/synchronization"
    $jobs = @((Invoke-GraphWithRetry -Uri "$base/jobs").value)

    $jobOutputs = @()
    foreach ($job in $jobs) {
        # Schema = the actual provisioning rules. A failure here must not hide the job itself.
        $rules = @()
        $schemaError = $null
        try {
            $schema = Invoke-GraphWithRetry -Uri "$base/jobs/$($job.id)/schema"
            foreach ($rule in @($schema.synchronizationRules)) {
                $objectMappings = @()
                foreach ($om in @($rule.objectMappings)) {
                    $attrMappings = @()
                    foreach ($am in @($om.attributeMappings)) {
                        $attrMappings += [ordered]@{
                            sourceType       = $am.source.type
                            # "expression" holds the transformation (e.g. Join(...)); "name" is a direct attribute.
                            source           = $(if ($am.source.expression) { $am.source.expression } else { $am.source.name })
                            target           = $am.targetAttributeName
                            flowType         = $am.flowType
                            flowBehavior     = $am.flowBehavior
                            matchingPriority = $am.matchingPriority
                            defaultValue     = $am.defaultValue
                        }
                    }
                    $objectMappings += [ordered]@{
                        name             = $om.name
                        enabled          = $om.enabled
                        sourceObject     = $om.sourceObjectName
                        targetObject     = $om.targetObjectName
                        scope            = $om.scope
                        attributeMappings = @($attrMappings)
                    }
                }
                $rules += [ordered]@{
                    id              = $rule.id
                    name            = $rule.name
                    priority        = $rule.priority
                    editable        = $rule.editable
                    sourceDirectory = $rule.sourceDirectoryName
                    targetDirectory = $rule.targetDirectoryName
                    objectMappings  = @($objectMappings)
                }
            }
        }
        catch { $schemaError = $_.Exception.Message }

        $jobOutputs += [ordered]@{
            jobId        = $job.id
            templateId   = $job.templateId
            type         = $(if ($job.templateId -eq 'scim') { 'SCIM (custom, non-gallery)' } else { 'Gallery connector' })
            scheduleState = $job.schedule.state
            statusCode   = $job.status.code
            quarantine   = $job.status.quarantine
            lastSuccessfulRun = ConvertTo-IsoString $job.status.lastSuccessfulExecution.timeEnded
            rules        = @($rules)
            schemaError  = $schemaError
        }
    }

    $label = 'None'
    if ($jobOutputs.Count -gt 0) {
        $label = if (@($jobOutputs | Where-Object { $_.templateId -eq 'scim' }).Count -gt 0) { 'SCIM' } else { 'Gallery connector' }
    }

    return [ordered]@{
        configured = ($jobOutputs.Count -gt 0)
        type       = $label
        jobs       = @($jobOutputs)
        error      = $null
    }
}

# ------------------------------------------------------------------------------------------------
# 1. Prerequisites and sign-in
# ------------------------------------------------------------------------------------------------

if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication)) {
    throw "Module 'Microsoft.Graph.Authentication' not found. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser"
}
Import-Module Microsoft.Graph.Authentication -ErrorAction Stop

if (-not (Test-Path -LiteralPath $TemplatePath)) {
    throw "Report template not found: $TemplatePath (keep ReportTemplate.html next to this script)."
}

# Browser sign-in instead of WAM. The SDK acquires a token per request and persists this option, so it stays
# off for the whole run and the previous value is restored at the end (or by the trap on a terminating error).
$wamWasDisabled = (Get-MgGraphOption).DisableLoginByWAM
Set-MgGraphOption -DisableLoginByWAM $true
trap {
    if ($null -ne $wamWasDisabled) { Set-MgGraphOption -DisableLoginByWAM $wamWasDisabled }
    break
}

# Reuse an existing session only if it was created by THIS custom app, in this tenant, with every
# scope we need; otherwise sign in again (delegated, custom application).
$ctx = Get-MgContext
$missing = @($RequiredScopes | Where-Object { -not $ctx -or $ctx.Scopes -notcontains $_ })
$sameApp = $ctx -and ($ctx.ClientId -eq $ClientId) -and ($ctx.TenantId -eq $TenantId)   # a domain name forces a (silent) re-sign-in
try {
    if (-not $ctx -or $missing.Count -gt 0 -or -not $sameApp) {
        Write-Host "Signing in to Microsoft Graph with custom app $ClientId (read-only delegated scopes)..." -ForegroundColor Cyan
        Connect-MgGraph -ClientId $ClientId -TenantId $TenantId -Scopes $RequiredScopes -NoWelcome | Out-Null
        $ctx = Get-MgContext
    }

    $org = (Invoke-GraphWithRetry -Uri 'https://graph.microsoft.com/v1.0/organization?$select=id,displayName').value | Select-Object -First 1
}
catch {
    $detail = Get-ErrorDetail -ErrorRecord $_
    $hint = Get-ErrorHint -Text $detail
    Write-Host 'Sign-in or the first Microsoft Graph call failed.' -ForegroundColor Red
    Write-Host $detail -ForegroundColor Red
    if ($hint) { Write-Host "Hint: $hint" -ForegroundColor Yellow }
    throw 'Authentication failed. See the details above.'
}
Write-Host "Connected to tenant: $($org.displayName) ($($org.id))" -ForegroundColor Green

# ------------------------------------------------------------------------------------------------
# 2. Bulk data (few calls, reused for every app)
# ------------------------------------------------------------------------------------------------

Write-Host 'Reading service principals...' -ForegroundColor Cyan
$spSelect = 'id,appId,displayName,description,appOwnerOrganizationId,servicePrincipalType,preferredSingleSignOnMode,' +
            'loginUrl,replyUrls,samlSingleSignOnSettings,tags,accountEnabled,appRoleAssignmentRequired,homepage,' +
            'publisherName,verifiedPublisher,notificationEmailAddresses,preferredTokenSigningKeyThumbprint,' +
            'keyCredentials,servicePrincipalNames,signInAudience'
$allSps = Get-GraphPaged -Uri ("https://graph.microsoft.com/v1.0/servicePrincipals?`$top=999&`$select=$spSelect")

# Client-side filtering keeps the Graph query simple and avoids "advanced query" requirements.
$sps = @($allSps | Where-Object {
        $isMicrosoft = $MicrosoftOwnerTenantIds -contains $_.appOwnerOrganizationId
        $isManagedId = $_.servicePrincipalType -eq 'ManagedIdentity'
        ($IncludeMicrosoftApps -or -not $isMicrosoft) -and ($IncludeManagedIdentities -or -not $isManagedId)
    })
$sps = @($sps | Sort-Object -Property displayName)
if ($MaxApps -gt 0) { $sps = @($sps | Select-Object -First $MaxApps) }
Write-Host ("Found {0} service principals, {1} remain after filtering." -f @($allSps).Count, $sps.Count)

Write-Host 'Reading app registrations (for optional claims and redirect URIs)...' -ForegroundColor Cyan
$appSelect = 'id,appId,displayName,signInAudience,groupMembershipClaims,optionalClaims,identifierUris,api,web,spa,publicClient'
$appByAppId = @{}
foreach ($a in (Get-GraphPaged -Uri ("https://graph.microsoft.com/v1.0/applications?`$top=999&`$select=$appSelect"))) {
    $appByAppId[$a.appId] = $a
}

Write-Host 'Reading claims mapping and token issuance policies...' -ForegroundColor Cyan
$claimsMappingBySp  = Get-PolicyAssignmentMap -PolicyType claimsMappingPolicies
$tokenIssuanceBySp  = Get-PolicyAssignmentMap -PolicyType tokenIssuancePolicies

# ------------------------------------------------------------------------------------------------
# 3. Per-application analysis
# ------------------------------------------------------------------------------------------------

$results = @()   # += on object arrays is optimised in PowerShell 7.5+ (still correct, but copies, on 5.1)
$index = 0

foreach ($sp in $sps) {
    $index++
    Write-Progress -Activity 'Analysing enterprise applications' -Status "$index of $($sps.Count): $($sp.displayName)" -CurrentOperation 'Resolving sign-in method and claims' -PercentComplete (($index / [math]::Max($sps.Count, 1)) * 100)

    $errors = @()
    $app = $appByAppId[$sp.appId]   # $null when the registration lives in another tenant

    # --- Sign-in method ---------------------------------------------------------------------
    $method = Resolve-SignInMethod -ServicePrincipal $sp -AppRegistration $app

    # --- Claims -----------------------------------------------------------------------------
    $cmPolicies = @(); if ($claimsMappingBySp.ContainsKey($sp.id)) { $cmPolicies = @($claimsMappingBySp[$sp.id]) }
    $tiPolicies = @(); if ($tokenIssuanceBySp.ContainsKey($sp.id)) { $tiPolicies = @($tokenIssuanceBySp[$sp.id]) }
    $optional   = Get-OptionalClaimsSummary -AppRegistration $app
    $groupClaims = if ($app) { $app.groupMembershipClaims } else { $null }
    $hasGroupClaims = $groupClaims -and ($groupClaims -ne 'None')

    # List WHERE custom claims come from so the report can explain it.
    $claimSources = @()
    if ($cmPolicies.Count -gt 0) { $claimSources += 'Claims mapping policy' }
    if ($tiPolicies.Count -gt 0) { $claimSources += 'Token issuance policy' }
    if ($optional.HasAny)        { $claimSources += 'Optional claims (app registration)' }
    if ($hasGroupClaims)         { $claimSources += 'Group membership claims' }

    # --- Provisioning (SCIM) ----------------------------------------------------------------
    $prov = [ordered]@{ configured = $false; type = 'None'; jobs = @(); error = $null }
    if (-not $SkipProvisioning) {
        Write-Progress -Activity 'Analysing enterprise applications' -Status "$index of $($sps.Count): $($sp.displayName)" -CurrentOperation 'Querying provisioning (SCIM) jobs and schema' -PercentComplete (($index / [math]::Max($sps.Count, 1)) * 100)
        try { $prov = Get-ProvisioningInfo -ServicePrincipalId $sp.id }
        catch {
            $prov.error = $_.Exception.Message
            $errors += "Provisioning: $($_.Exception.Message)"
        }
    }

    # --- Assemble the record ----------------------------------------------------------------
    $results += [ordered]@{
            id                    = $sp.id
            appId                 = $sp.appId
            displayName           = $sp.displayName
            description           = $sp.description
            publisherName         = $sp.publisherName
            verifiedPublisher     = $(if ($sp.verifiedPublisher.displayName) { $sp.verifiedPublisher.displayName } else { $null })
            ownerTenantId         = $sp.appOwnerOrganizationId
            isHomeTenantApp       = ($sp.appOwnerOrganizationId -eq $org.id)
            servicePrincipalType  = $sp.servicePrincipalType
            accountEnabled        = $sp.accountEnabled
            assignmentRequired    = $sp.appRoleAssignmentRequired
            homepage              = $sp.homepage
            tags                  = @($sp.tags)
            notificationEmails    = @($sp.notificationEmailAddresses)
            hasAppRegistration    = [bool]$app
            signIn                = [ordered]@{
                method                = $method.Method
                methodSource          = $method.Source
                evidence              = $method.Evidence
                preferredSingleSignOnMode = $sp.preferredSingleSignOnMode
                loginUrl              = $sp.loginUrl
                replyUrls             = @($sp.replyUrls)
                identifierUris        = $(if ($app) { @($app.identifierUris) } else { @($sp.servicePrincipalNames | Where-Object { $_ -notmatch '^[0-9a-fA-F-]{36}$' }) })
                redirectUris          = [ordered]@{
                    web          = $(if ($app) { @($app.web.redirectUris) } else { @() })
                    spa          = $(if ($app) { @($app.spa.redirectUris) } else { @() })
                    publicClient = $(if ($app) { @($app.publicClient.redirectUris) } else { @() })
                }
                signInAudience        = $(if ($app) { $app.signInAudience } else { $sp.signInAudience })
                samlSettings          = $sp.samlSingleSignOnSettings
                signingCertificates   = Get-SigningCertificateSummary -ServicePrincipal $sp
            }
            claims                = [ordered]@{
                hasCustomClaims       = ($claimSources.Count -gt 0)
                sources               = @($claimSources)
                claimsMappingPolicies = @($cmPolicies)
                tokenIssuancePolicies = @($tiPolicies)
                optionalClaims        = $optional.Value
                groupMembershipClaims = $groupClaims
                acceptMappedClaims    = $(if ($app) { $app.api.acceptMappedClaims } else { $null })
            }
            provisioning          = $prov
            errors                = @($errors)
        }
}
Write-Progress -Activity 'Analysing enterprise applications' -Completed

# ------------------------------------------------------------------------------------------------
# 4. Write JSON + HTML
# ------------------------------------------------------------------------------------------------

$appsArray = @($results)

$report = [ordered]@{
    metadata     = [ordered]@{
        tenantId             = $org.id
        tenantName           = $org.displayName
        generatedAtUtc       = (Get-Date).ToUniversalTime().ToString('o')
        includedMicrosoftApps = [bool]$IncludeMicrosoftApps
        provisioningScanned  = (-not $SkipProvisioning)
        totalApplications    = $appsArray.Count
        withCustomClaims     = @($appsArray | Where-Object { $_.claims.hasCustomClaims }).Count
        withProvisioning     = @($appsArray | Where-Object { $_.provisioning.configured }).Count
    }
    applications = $appsArray
}

if (-not (Test-Path -LiteralPath $OutputPath)) { New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null }
$jsonPath = Join-Path -Path $OutputPath -ChildPath 'EnterpriseApps.json'
$htmlPath = Join-Path -Path $OutputPath -ChildPath 'EnterpriseApps.html'

$json = $report | ConvertTo-Json -Depth 30
[System.IO.File]::WriteAllText($jsonPath, $json, (New-Object System.Text.UTF8Encoding($false)))

# Embed the JSON in the HTML. "<" is escaped as \u003c (valid inside JSON strings) so that app
# data can never close the <script> element. String.Replace is used (not -replace) because the
# JSON may contain '$' characters that are special in regex replacement strings.
$safeJson = $json.Replace('<', '\u003c')
$template = [System.IO.File]::ReadAllText($TemplatePath, [System.Text.Encoding]::UTF8)
if (-not $template.Contains('__APP_DATA__')) { throw 'ReportTemplate.html does not contain the __APP_DATA__ placeholder.' }
$html = $template.Replace('__APP_DATA__', $safeJson)
[System.IO.File]::WriteAllText($htmlPath, $html, (New-Object System.Text.UTF8Encoding($false)))

Write-Host ''
Write-Host "Applications analysed : $($appsArray.Count)" -ForegroundColor Green
Write-Host "  with custom claims  : $($report.metadata.withCustomClaims)"
Write-Host "  with provisioning   : $($report.metadata.withProvisioning)"
Write-Host "JSON : $jsonPath"
Write-Host "HTML : $htmlPath"

Set-MgGraphOption -DisableLoginByWAM $wamWasDisabled

if ($OpenReport) { Start-Process -FilePath $htmlPath }
