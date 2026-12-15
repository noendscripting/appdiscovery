<#
.SYNOPSIS
    Dependency-free test runner for Get-EntraEnterpriseAppDiscovery.ps1 (no Pester, no Graph sign-in).

.DESCRIPTION
    - Functions are extracted from the script with the PowerShell parser and defined here, so the
      script's top-level discovery code (sign-in, file output) is never executed.
    - Microsoft Graph is faked by overriding Invoke-MgGraphRequest with canned responses from
      fixtures/graph-responses.json (keyed by request URI).
    - Each test is independent; the runner exits 1 if any test fails.

    Run: pwsh -NoProfile -File ./tests/Invoke-Tests.ps1
#>

[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

$repoRoot     = Split-Path -Path $PSScriptRoot -Parent
$scriptPath   = Join-Path $repoRoot 'Get-EntraEnterpriseAppDiscovery.ps1'
$templatePath = Join-Path $repoRoot 'ReportTemplate.html'
$fixturePath  = Join-Path $PSScriptRoot 'fixtures/graph-responses.json'

# ------------------------------------------------------------------------------------------------
# Load the functions under test (parse only, never run the script body)
# ------------------------------------------------------------------------------------------------

$tokens = $null; $parseErrors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$parseErrors)
$functionAsts = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false)
. ([scriptblock]::Create((($functionAsts | ForEach-Object { $_.Extent.Text }) -join "`n")))

# ------------------------------------------------------------------------------------------------
# Graph fake
# ------------------------------------------------------------------------------------------------

$script:Fixtures   = Get-Content -LiteralPath $fixturePath -Raw | ConvertFrom-Json
$script:GraphCalls = New-Object System.Collections.Generic.List[string]

function Invoke-MgGraphRequest {
    [CmdletBinding()]
    param([string]$Method, [string]$Uri, [string]$OutputType)
    $script:GraphCalls.Add($Uri)
    $entry = $script:Fixtures.PSObject.Properties[$Uri]
    if (-not $entry) { throw "No fixture for $Uri" }
    return $entry.Value
}

# ------------------------------------------------------------------------------------------------
# Minimal assertion + runner helpers
# ------------------------------------------------------------------------------------------------

$script:Passed = 0
$script:Failed = @()

function Assert-Equal {
    param($Expected, $Actual, [string]$Message = '')
    if ($Expected -ne $Actual) { throw "Expected '$Expected' but got '$Actual'. $Message" }
}

function Assert-True {
    param($Condition, [string]$Message = 'Condition was false')
    if (-not $Condition) { throw $Message }
}

function Test-Case {
    param([string]$Name, [scriptblock]$Body)
    try {
        & $Body
        $script:Passed++
        Write-Host "  PASS  $Name" -ForegroundColor Green
    }
    catch {
        $script:Failed += "$Name : $($_.Exception.Message)"
        Write-Host "  FAIL  $Name - $($_.Exception.Message)" -ForegroundColor Red
    }
}

# ------------------------------------------------------------------------------------------------
# Tests
# ------------------------------------------------------------------------------------------------

Write-Host 'Script structure' -ForegroundColor Cyan

Test-Case 'script parses without errors' {
    Assert-Equal 0 @($parseErrors).Count
}

Test-Case 'expected functions are present' {
    $names = $functionAsts | ForEach-Object { $_.Name }
    foreach ($n in 'ConvertTo-IsoString', 'Invoke-GraphWithRetry', 'Get-GraphPaged', 'Get-PolicyAssignmentMap',
        'Resolve-SignInMethod', 'Get-SigningCertificateSummary', 'Get-OptionalClaimsSummary', 'Get-ProvisioningInfo') {
        Assert-True ($names -contains $n) "Missing function $n"
    }
}

Write-Host 'ConvertTo-IsoString' -ForegroundColor Cyan

Test-Case 'null stays null' { Assert-True ($null -eq (ConvertTo-IsoString $null)) }
Test-Case 'DateTime becomes UTC ISO-8601' {
    $s = ConvertTo-IsoString ([datetime]::SpecifyKind([datetime]'2026-12-14T02:10:00', 'Utc'))
    Assert-True ($s.StartsWith('2026-12-14T02:10:00') -and $s.EndsWith('Z')) "Got $s"
}
Test-Case 'strings pass through' { Assert-Equal 'abc' (ConvertTo-IsoString 'abc') }

Write-Host 'Get-GraphPaged' -ForegroundColor Cyan

Test-Case 'follows @odata.nextLink and merges pages' {
    # The function returns ,array; assigning (not wrapping in @()) yields the inner array.
    $items = Get-GraphPaged -Uri 'https://graph.microsoft.com/v1.0/test/paged'
    Assert-Equal 3 $items.Count
    Assert-Equal 'p3' $items[2].id
}

Write-Host 'Resolve-SignInMethod' -ForegroundColor Cyan

Test-Case 'explicit saml' {
    $r = Resolve-SignInMethod -ServicePrincipal ([pscustomobject]@{ preferredSingleSignOnMode = 'saml' }) -AppRegistration $null
    Assert-Equal 'SAML' $r.Method; Assert-Equal 'explicit' $r.Source
}
Test-Case 'explicit password' {
    $r = Resolve-SignInMethod -ServicePrincipal ([pscustomobject]@{ preferredSingleSignOnMode = 'password' }) -AppRegistration $null
    Assert-Equal 'Password-based' $r.Method
}
Test-Case 'explicit linked' {
    $r = Resolve-SignInMethod -ServicePrincipal ([pscustomobject]@{ preferredSingleSignOnMode = 'linked' }) -AppRegistration $null
    Assert-Equal 'Linked' $r.Method
}
Test-Case 'infers OIDC from app registration redirect URIs' {
    $app = [pscustomobject]@{ web = [pscustomobject]@{ redirectUris = @('https://box.example/cb') }; spa = $null; publicClient = $null }
    $r = Resolve-SignInMethod -ServicePrincipal ([pscustomobject]@{ preferredSingleSignOnMode = $null; replyUrls = @() }) -AppRegistration $app
    Assert-Equal 'OIDC / OAuth 2.0 (inferred)' $r.Method; Assert-Equal 'inferred' $r.Source
}
Test-Case 'infers OIDC from service principal reply URLs' {
    $r = Resolve-SignInMethod -ServicePrincipal ([pscustomobject]@{ preferredSingleSignOnMode = $null; replyUrls = @('https://x/cb') }) -AppRegistration $null
    Assert-Equal 'OIDC / OAuth 2.0 (inferred)' $r.Method
}
Test-Case 'notSupported without redirects' {
    $r = Resolve-SignInMethod -ServicePrincipal ([pscustomobject]@{ preferredSingleSignOnMode = 'notSupported'; replyUrls = @() }) -AppRegistration $null
    Assert-Equal 'Not supported' $r.Method
}
Test-Case 'nothing configured' {
    $r = Resolve-SignInMethod -ServicePrincipal ([pscustomobject]@{ preferredSingleSignOnMode = $null; replyUrls = @() }) -AppRegistration $null
    Assert-Equal 'None / not determined' $r.Method
}

Write-Host 'Get-SigningCertificateSummary' -ForegroundColor Cyan

Test-Case 'reads thumbprint, expiry and active flag for Sign certs only' {
    $sp = [pscustomobject]@{
        preferredTokenSigningKeyThumbprint = 'ABCD'
        keyCredentials = @(
            [pscustomobject]@{ usage = 'Sign';   displayName = 'cert'; type = 'AsymmetricX509Cert'; customKeyIdentifier = 'q80='; startDateTime = [datetime]'2024-01-01'; endDateTime = [datetime]'2099-01-01' },
            [pscustomobject]@{ usage = 'Verify'; displayName = 'other'; customKeyIdentifier = 'q80='; endDateTime = [datetime]'2099-01-01' }
        )
    }
    $c = Get-SigningCertificateSummary -ServicePrincipal $sp
    Assert-Equal 1 $c.Count
    Assert-Equal 'ABCD' $c[0].thumbprint
    Assert-True ($c[0].daysUntilExpiry -gt 0) 'Expected positive daysUntilExpiry'
    Assert-True ([bool]$c[0].isActive) 'Expected isActive'
}
Test-Case 'expired certificate has negative days' {
    $sp = [pscustomobject]@{ keyCredentials = @([pscustomobject]@{ usage = 'Sign'; endDateTime = [datetime]'2020-01-01' }) }
    $c = Get-SigningCertificateSummary -ServicePrincipal $sp
    Assert-True ($c[0].daysUntilExpiry -lt 0) 'Expected negative daysUntilExpiry'
}
Test-Case 'no certificates gives empty array' {
    $c = Get-SigningCertificateSummary -ServicePrincipal ([pscustomobject]@{ keyCredentials = @() })
    Assert-Equal 0 $c.Count
}

Write-Host 'Get-OptionalClaimsSummary' -ForegroundColor Cyan

Test-Case 'detects configured optional claims' {
    $app = [pscustomobject]@{ optionalClaims = [pscustomobject]@{ idToken = @([pscustomobject]@{ name = 'email' }); accessToken = @(); saml2Token = @() } }
    Assert-True (Get-OptionalClaimsSummary -AppRegistration $app).HasAny
}
Test-Case 'empty optional claims are not custom' {
    $app = [pscustomobject]@{ optionalClaims = [pscustomobject]@{ idToken = @(); accessToken = @(); saml2Token = @() } }
    Assert-True (-not (Get-OptionalClaimsSummary -AppRegistration $app).HasAny)
}
Test-Case 'missing app registration is handled' {
    Assert-True (-not (Get-OptionalClaimsSummary -AppRegistration $null).HasAny)
}

Write-Host 'Get-PolicyAssignmentMap' -ForegroundColor Cyan

Test-Case 'maps service principal to parsed claims mapping policy' {
    $map = Get-PolicyAssignmentMap -PolicyType claimsMappingPolicies
    Assert-True ($map.ContainsKey('sp-salesforce')) 'Service principal not mapped'
    Assert-Equal 'Salesforce claims' $map['sp-salesforce'][0].displayName
    Assert-Equal 1 $map['sp-salesforce'][0].definition[0].ClaimsMappingPolicy.Version
}

Write-Host 'Get-ProvisioningInfo' -ForegroundColor Cyan

Test-Case 'returns SCIM job with rules and attribute mappings' {
    $p = Get-ProvisioningInfo -ServicePrincipalId 'sp-salesforce'
    Assert-True $p.configured
    Assert-Equal 'SCIM' $p.type
    Assert-Equal 'Quarantine' $p.jobs[0].statusCode
    $maps = @($p.jobs[0].rules[0].objectMappings[0].attributeMappings)
    Assert-Equal 2 $maps.Count
    Assert-Equal 'userPrincipalName' $maps[0].source
    Assert-True ($maps[1].source -like 'Join(*') 'Expression should be preferred over name'
}
Test-Case 'no jobs means not configured' {
    $p = Get-ProvisioningInfo -ServicePrincipalId 'sp-empty'
    Assert-True (-not $p.configured); Assert-Equal 'None' $p.type
}

Write-Host 'Report template' -ForegroundColor Cyan

Test-Case 'template has exactly one data placeholder inside the JSON script block' {
    $t = Get-Content -LiteralPath $templatePath -Raw
    Assert-Equal 1 ([regex]::Matches($t, '__APP_DATA__(?=</script>)')).Count
    Assert-True ($t -match '<script id="data" type="application/json">__APP_DATA__</script>') 'Placeholder not in data block'
}
Test-Case 'escaping < keeps JSON valid and cannot close the script element' {
    $json = '{"a":"</script><b>"}'
    $safe = $json.Replace('<', '\u003c')
    Assert-True (-not $safe.Contains('<')) 'Unescaped < remains'
    Assert-Equal '</script><b>' (($safe | ConvertFrom-Json).a)
}

# ------------------------------------------------------------------------------------------------
# Summary
# ------------------------------------------------------------------------------------------------

Write-Host ''
Write-Host ("{0} passed, {1} failed" -f $script:Passed, $script:Failed.Count)
if ($script:Failed.Count -gt 0) { $script:Failed | ForEach-Object { Write-Host "  - $_" -ForegroundColor Red }; exit 1 }
exit 0
