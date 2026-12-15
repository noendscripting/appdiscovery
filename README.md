# Entra Enterprise Application Discovery

> **Sample code, not a production script.** It is provided for illustration and discovery purposes. Review it, test it in a non-production tenant first, and adapt it to your own requirements before relying on it. See the [Disclaimer](#disclaimer).

Read-only PowerShell tooling that inventories the **non-Microsoft enterprise applications** in a Microsoft Entra ID tenant and reports, per application:

| Area | What is reported |
|---|---|
| **Preferred sign-in method** | SAML, OpenID Connect / OAuth 2.0, password-based, linked, or none. Includes SAML login URL, reply (ACS) URLs, identifier URIs, relay state and signing certificate expiry. |
| **Custom claims** | Claims mapping policies, token issuance policies, optional claims, group membership claims. |
| **Provisioning (SCIM)** | Provisioning jobs, whether they are custom SCIM or gallery connectors, schedule/status/quarantine, and the full rule set (object mappings, scoping filters, attribute mappings). |

Output:

- `output/EnterpriseApps.json` - machine-readable results.
- `output/EnterpriseApps.html` - self-contained, offline report with search, filters and per-application tabs.

## Files

| File | Purpose |
|---|---|
| `Get-EntraEnterpriseAppDiscovery.ps1` | The discovery script. Calls Microsoft Graph and writes the JSON and HTML files. |
| `ReportTemplate.html` | HTML/CSS/JS template. The script injects the JSON into it. Must stay next to the script. |
| `tests/Invoke-Tests.ps1` | Dependency-free test runner (Graph is faked). Run: `pwsh -NoProfile -File ./tests/Invoke-Tests.ps1` |
| `tests/fixtures/` | Canned Graph responses used by the tests. |
| `README.md` | This document. |

## Requirements

- Windows PowerShell 5.1 or PowerShell 7+.
- One module only: **Microsoft.Graph.Authentication** 2.0 or later.

  ```powershell
  Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
  ```

- Delegated Microsoft Graph permissions (read-only, **admin consent** required once per tenant) on your own **custom app registration** (see [Create the app registration](#create-the-app-registration-in-the-entra-portal)):

  | Permission | Used for |
  |---|---|
  | `Application.Read.All` | Service principals and app registrations |
  | `Policy.Read.All` | Claims mapping and token issuance policies |
  | `Synchronization.Read.All` | Provisioning jobs and schemas |

- The signed-in account needs a directory role such as **Global Reader**, **Application Administrator** or **Cloud Application Administrator**.

The script never writes to the tenant (only HTTP `GET`), and never requests provisioning secrets or private key material.

## Create the app registration in the Entra portal

The script signs in **as a user** (delegated access) through a custom app registration that you own, instead of the default *Microsoft Graph Command Line Tools* app. It runs `Connect-MgGraph -ClientId <app-id> -TenantId <tenant-id> -Scopes ...` ([documentation](https://learn.microsoft.com/en-us/powershell/module/microsoft.graph.authentication/connect-mggraph?view=graph-powershell-1.0#delegated-access-custom-application-for-microsoft-graph-powershell)). No client secret or certificate is needed.

You need an account that can create app registrations and grant admin consent (for example **Application Administrator**, **Cloud Application Administrator** or **Global Administrator**).

1. Sign in to the [Microsoft Entra admin center](https://entra.microsoft.com) and go to **Entra ID** > **App registrations** > **New registration**.
2. Enter a name, for example `Enterprise App Discovery`.
3. Under **Supported account types** choose **Accounts in this organizational directory only (Single tenant)**.
4. Under **Redirect URI** select the platform **Public client/native (mobile & desktop)** and enter `http://localhost`. (This can also be added later under **Authentication**.)
5. Select **Register**.
6. On the **Overview** page copy the **Application (client) ID** and **Directory (tenant) ID**. They are the values for `-ClientId` and `-TenantId`.
7. Go to **Authentication** and check two things, then select **Save**:
   - Under **Mobile and desktop applications**, the redirect URI `http://localhost` is listed.
   - Under **Advanced settings** (in the newer portal: the **Settings** tab), **Allow public client flows** is set to **Yes**. This is **required**. Without it, sign-in fails with `AADSTS7000218` ("request body must contain client_assertion or client_secret").
8. Go to **API permissions** > **Add a permission** > **Microsoft Graph** > **Delegated permissions** and add:
   - `Application.Read.All`
   - `Policy.Read.All`
   - `Synchronization.Read.All`

   Leave the default `User.Read` permission in place.
9. Select **Grant admin consent for <your tenant>** and confirm. All permissions should show a green check under **Status**.
10. Do **not** create a client secret or certificate. The script uses interactive user sign-in only.
11. Run the script with the two IDs. A browser window opens for sign-in; complete it with an account that has a suitable directory role (see Requirements):

    ```powershell
    .\Get-EntraEnterpriseAppDiscovery.ps1 -ClientId <application-client-id> -TenantId <directory-tenant-id>
    ```

Checklist if sign-in fails:

| Setting on the app registration | Required value |
|---|---|
| Supported account types | Single tenant (this organizational directory only) |
| Redirect URI (Mobile and desktop applications) | `http://localhost` |
| Allow public client flows | **Yes** |
| Delegated permissions | `Application.Read.All`, `Policy.Read.All`, `Synchronization.Read.All` |
| Admin consent | Granted for the tenant |

Notes:

- The script turns off the Windows account broker (WAM) for the duration of the run and restores your previous setting afterwards, so it always uses the browser sign-in and no `ms-appx-web://Microsoft.AAD.BrokerPlugin/...` redirect URI is needed.
- Permission and setting changes can take a minute or two to apply. If you changed them right before a run, wait briefly and retry.
- All permissions are read-only and delegated: the script can only see what the signed-in user is allowed to see, so that user still needs a suitable directory role (see Requirements).
- To limit who can use the app, open **Enterprise applications** > your app > **Properties**, set **Assignment required?** to **Yes**, and assign only the intended users under **Users and groups**.

## Usage

```powershell
# Full scan of the tenant (ClientId and TenantId come from your app registration)
.\Get-EntraEnterpriseAppDiscovery.ps1 -ClientId <app-id> -TenantId contoso.onmicrosoft.com

# Custom output folder, open the report when done
.\Get-EntraEnterpriseAppDiscovery.ps1 -ClientId <app-id> -TenantId <tenant-id> -OutputPath C:\Reports -OpenReport

# Quick test: first 10 apps, skip provisioning
.\Get-EntraEnterpriseAppDiscovery.ps1 -ClientId <app-id> -TenantId <tenant-id> -MaxApps 10 -SkipProvisioning
```

### Parameters

| Parameter | Description |
|---|---|
| `-ClientId` | **Required.** Application (client) ID of your custom app registration. |
| `-TenantId` | **Required.** Directory (tenant) ID or domain that hosts the app registration. |
| `-OutputPath` | Output folder (created if missing). Default: `.\output` next to the script. |
| `-IncludeMicrosoftApps` | Also include first-party Microsoft apps. Default: excluded. |
| `-IncludeManagedIdentities` | Also include managed identities. Default: excluded. |
| `-SkipProvisioning` | Do not query provisioning (SCIM). Much faster on large tenants. |
| `-MaxApps` | Stop after N apps (0 = all). |
| `-OpenReport` | Open the HTML report in the default browser. |

## How it works

1. **Sign in** with `Connect-MgGraph -ClientId ... -TenantId ...` (delegated access through your custom app) using the three read-only scopes. An existing session is reused only if it was created by the same app and tenant and already has the scopes.
2. **Bulk reads** (done once, not per app): all service principals, all app registrations, and all claims mapping / token issuance policies together with the objects each policy applies to.
3. **Filter**: apps whose `appOwnerOrganizationId` is a Microsoft tenant are excluded:
   - `f8cdef31-a31e-4b4a-93e4-5f571e91255a` (Microsoft Services)
   - `72f988bf-86f1-41af-91ab-2d7cd011db47` (Microsoft corporate)

   Edit `$MicrosoftOwnerTenantIds` in the script to change the list.
4. **Per-app analysis**: sign-in method, claims sources, and (unless skipped) provisioning jobs plus schema.
5. **Output**: JSON file, and an HTML file created by embedding the JSON in `ReportTemplate.html`.

All Graph calls go through a helper that follows paging links and retries on throttling (HTTP 429) and transient 5xx errors, honouring `Retry-After`.

### How the sign-in method is determined

| Condition | Reported as | `methodSource` |
|---|---|---|
| `preferredSingleSignOnMode` = `saml` | SAML | explicit |
| `preferredSingleSignOnMode` = `oidc` | OpenID Connect | explicit |
| `preferredSingleSignOnMode` = `password` / `linked` | Password-based / Linked | explicit |
| Mode empty, app registration has redirect URIs, or the service principal has reply URLs | OIDC / OAuth 2.0 (inferred) | inferred |
| `preferredSingleSignOnMode` = `notSupported` | Not supported | explicit |
| Nothing found | None / not determined | inferred |

Graph usually leaves `preferredSingleSignOnMode` empty for OIDC/OAuth apps, which is why OIDC is inferred. Treat `inferred` values as a strong hint, not proof.

> **Note:** `preferredSingleSignOnMode` is **not a reliable indicator when it is empty**. An empty value does not mean the app has no single sign-on, and the inferred result (OIDC / OAuth 2.0, or "None / not determined") can be wrong. Apps reported as `inferred` or `None / not determined` must be checked manually in the Entra admin center (**Enterprise applications** > the app > **Single sign-on**).

### Where custom claims come from

| Source | Notes |
|---|---|
| Claims mapping policy | The portal's **Attributes & Claims** blade stores customisations here for SAML/OIDC apps. Policies created with Graph/PowerShell also appear here. |
| Token issuance policy | Legacy policy type (for example SAML token lifetime/format settings). |
| Optional claims | Defined on the **app registration**; readable only when the registration is in this tenant. |
| `groupMembershipClaims` | Group claims on the app registration. |

For gallery/multi-tenant apps the registration is in the publisher's tenant, so only policies assigned in your tenant can be shown. The HTML report states this on the Claims tab.

### Provisioning (SCIM)

Provisioning jobs are read from `/servicePrincipals/{id}/synchronization/jobs`. A job with `templateId = scim` is custom (non-gallery) SCIM; other templates are gallery connectors. The job schema is read to list rules, object mappings, scoping filters and attribute mappings.

An app with no provisioning returns an error from Graph for some app types; the script records this as "no provisioning" or as a per-app error and continues.

## JSON structure

```text
metadata        tenantId, tenantName, generatedAtUtc, counters, flags
applications[]
  id, appId, displayName, description, publisherName, verifiedPublisher,
  ownerTenantId, isHomeTenantApp, servicePrincipalType, accountEnabled,
  assignmentRequired, homepage, tags, notificationEmails, hasAppRegistration
  signIn          method, methodSource, evidence, preferredSingleSignOnMode, loginUrl,
                  replyUrls, identifierUris, redirectUris{web,spa,publicClient},
                  signInAudience, samlSettings, signingCertificates[]
  claims          hasCustomClaims, sources[], claimsMappingPolicies[],
                  tokenIssuancePolicies[], optionalClaims, groupMembershipClaims,
                  acceptMappedClaims
  provisioning    configured, type (None|SCIM|Gallery connector), jobs[], error
  errors[]
```

## HTML report

Open `EnterpriseApps.html` in any modern browser; it needs no server or internet access.

- **Left pane**: free-text search (name, IDs, URLs), sign-in method filter, "only apps with custom claims" and "only apps with provisioning" filters.
- **Right pane tabs**: Overview, Sign-in, Claims, Provisioning, Raw JSON (with per-app JSON download).
- SAML signing certificates are highlighted when expired or expiring in under 60 days.

The report contains tenant configuration data (URLs, policies, attribute mappings). Handle and share it as sensitive.

## Troubleshooting

| Symptom | Cause / fix |
|---|---|
| `Insufficient privileges` or HTTP 403 | Admin consent for the three scopes is missing on the app registration, or the account lacks a suitable directory role. |
| `AADSTS65001` (consent required) | Grant admin consent on the app's **API permissions** page. |
| `AADSTS50011` (redirect URI mismatch) | Add `http://localhost` under **Mobile and desktop applications** on the app registration. |
| `AADSTS700016` (application not found) | Wrong `-ClientId`, or `-TenantId` is not the tenant hosting the app registration. |
| `AADSTS7000218` (request body must contain `client_assertion` or `client_secret`) | The app registration is treated as a confidential client. Open **Authentication** > **Advanced settings** (or **Settings**) and set **Allow public client flows** to **Yes**, then **Save**. Wait a minute and run again. No client secret is needed. |
| `InteractiveBrowserCredential authentication failed: User canceled authentication` | The sign-in window was closed, or it opened behind another window (common in the VS Code terminal) and timed out. Run again from a standalone PowerShell window and complete the prompt. The script already uses the browser sign-in (WAM is turned off during the run), so also make sure `http://localhost` is a redirect URI of the app and **Allow public client flows** is **Yes**. |
| Provisioning column errors for many apps | Often means the app does not support provisioning; use `-SkipProvisioning` if the noise is unwanted. |
| Slow run | Provisioning needs 1-2 calls per app. Use `-SkipProvisioning` or `-MaxApps` for testing. |
| Throttling messages with `-Verbose` | Normal; the script waits and retries automatically. |
| Template not found | Keep `ReportTemplate.html` in the same folder as the script. |

## Limitations

- OIDC detection is inferred when `preferredSingleSignOnMode` is empty. An empty value is not a reliable indicator, so those apps need to be verified in the Entra admin center UI.
- Claims defined by the publisher in the registration of a gallery app (other tenant) are not visible.
- Only delegated sign-in through a custom app registration is implemented; for unattended use, adapt the `Connect-MgGraph` call to app-only authentication with the equivalent application permissions.

## Disclaimer

**This is sample code and is not intended for production use.**

THIS SAMPLE CODE AND ANY RELATED INFORMATION ARE PROVIDED "AS IS" WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESSED OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE IMPLIED WARRANTIES OF MERCHANTABILITY AND/OR FITNESS FOR A PARTICULAR PURPOSE.

We grant You a nonexclusive, royalty-free right to use and modify the Sample Code and to reproduce and distribute the object code form of the Sample Code, provided that You agree: (i) to not use Our name, logo, or trademarks to market Your software product in which the Sample Code is embedded; (ii) to include a valid copyright notice on Your software product in which the Sample Code is embedded; and (iii) to indemnify, hold harmless, and defend Us and Our suppliers from and against any claims or lawsuits, including attorneys' fees, that arise or result from the use or distribution of the Sample Code.

Please note: None of the conditions outlined in the disclaimer above will supersede the terms and conditions contained within the Premier Customer Services Description.
