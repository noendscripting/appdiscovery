# Project Plan

**Status**: Awaiting Integration
**Created**: 2026-12-15
**Mode**: NEW

---

## 1. Project Overview

**Goal**: A PowerShell tool that uses a single module (Microsoft.Graph.Authentication) and no other third-party dependencies to inventory non-Microsoft Entra ID enterprise applications (SSO method, custom claims, SCIM provisioning) and emits a JSON file plus a navigable, self-contained static HTML report, with detailed code comments and a README. The project is designed so that every module is independently testable.

**App Type**: Static + API

**API Login**: No

**Mode**: NEW

**Deployment Plan**: No deployment plan found

---

## 2. Discovery Script — Worker

| Component | Technology |
|-----------|-----------|
| **Language** | PowerShell |
| **Runtime** | PowerShell 7 |
| **Framework** | Standalone PowerShell script (Microsoft.Graph.Authentication module only) |
| **Package Manager** | PowerShellGet (Install-Module) |
| **Test Runner** | Plain PowerShell assertions (no extra modules) |
| **Mocking Library** | Function overrides (no extra modules) |
| **Test Command** | pwsh -NoProfile -File ./tests/Invoke-Tests.ps1 |
| **Orchestration** | docker-compose |

> Local script, not an Azure-hosted API. **Only Microsoft.Graph.Authentication is required**: it provides `Connect-MgGraph` and `Invoke-MgGraphRequest`, and every Graph call is a plain REST request through `Invoke-MgGraphRequest` (no Microsoft.Graph.Applications or Identity.SignIns modules, no Pester, no other gallery modules). The script signs in with read-only scopes (`Application.Read.All`, `Policy.Read.All`, `Synchronization.Read.All`), enumerates service principals, excludes known Microsoft first-party apps, and classifies each remaining app:
> - **SSO mode**: SAML, OIDC/OAuth, password, linked, or none (from `preferredSingleSignOnMode`, `samlSingleSignOnSettings`, and OAuth grants/redirect URIs).
> - **Custom claims**: claims mapping policies, SAML claims configured in the UI, and optional claims.
> - **SCIM provisioning**: synchronization jobs, schema, and rules.
>
> Results are written to `output/EnterpriseApps.json`, then embedded into a single `output/EnterpriseApps.html` built from `ReportTemplate.html`. Every script carries detailed explanatory comments, and a detailed `README.md` documents setup, scopes, usage, and output format.

---

## 3. Report Viewer — Frontend

| Component | Technology |
|-----------|-----------|
| **Language** | JavaScript |
| **Framework** | Plain HTML/CSS/JS (single self-contained file, no build step) |
| **Package Manager** | None |
| **Test Runner** | Plain PowerShell assertions (no extra modules) |
| **Mocking Library** | Function overrides (no extra modules) |
| **Test Command** | pwsh -NoProfile -File ./tests/Invoke-Tests.ps1 |

---

## 4. Services Required

| Azure Service | Role in App | Environment Variable | Default Value (Local) | Classification |
|---------------|------------|---------------------|----------------------|----------------|
| Microsoft Graph (Entra ID) | Read-only source of enterprise app, claims, and provisioning data | AZURE_TENANT_ID | (optional — interactive sign-in selects the tenant) | Essential |

---

## 5. Prerequisites

### Run

| Tool | Service(s) | Installed | Version |
|------|-----------|-----------|---------|
| PowerShell 7 | discovery-script | ✅ | 7.6.11 |
| Microsoft.Graph.Authentication | discovery-script | ✅ | 2.42.0 |

### Debug

| Tool / Extension | Service(s) | Installed | Version |
|------------------|-----------|-----------|---------|
| Microsoft Edge | report-viewer | ✅ | 159.0.4402.55 |

> No Azure emulators are needed, so no container runtime is required. Microsoft.Graph.Authentication is the only module dependency.

---

## 6. Design System & UI

**Component Library**: None (native HTML controls with hand-written CSS)
**Style Direction**: Calm, data-dense identity-audit console with flat panels, subtle elevation, 6px corners, and scannable tables and badges that make SSO method and SCIM status obvious at a glance. All CSS is hand-written and inlined in the file, with no third-party CSS or JS library, so the report opens offline from disk.
**Typography**: Segoe UI Variable, system-ui

### Color Palette

| Token | Hex | Usage |
|-------|-----|-------|
| `primary` | `#1F5FBF` | Primary buttons, links, active tab and nav item, selected filter chips |
| `accent`  | `#0E8A7D` | SCIM-enabled indicators, positive highlights, dashboard chart bars |
| `surface` | `#F4F6FA` | Page background and sidebar tint |
| `text`    | `#1B2433` | Application names, table cells, body copy |
| `muted`   | `#5B6678` | Tenant name, generated timestamp, claim source captions |
| `border`  | `#D9DFE8` | Table rules, card outlines, search input border |

### Pages

| Page | Route | Purpose | Layout |
|------|-------|---------|--------|
| Dashboard | `#/` | Summary of the inventory by sign-in method, custom claims, and SCIM coverage | `header, nav, main, grid, table, footer` |
| Applications | `#/apps` | Searchable, filterable list of all non-Microsoft enterprise apps | `header, nav, main, form, table, footer` |
| Application Detail | `#/apps/{id}` | Per-app settings navigated through SSO, Claims, and SCIM tabs | `header, nav, main, split(card-list|tabs), footer` |

> **Layout tokens are layout INTENT, not implementation.** The scaffold agent renders them using `Component Library` primitives per the scaffold skill's `frontend-quality-bar.md`.

### Sample Content

```
Dashboard — sign-in method breakdown (42 non-Microsoft enterprise apps, tenant contoso.onmicrosoft.com):
| Method           | Apps | Share |
| SAML             | 18   | 43%   |
| OIDC / OAuth     | 14   | 33%   |
| Password-based   | 4    | 10%   |
| Linked           | 2    | 5%    |
| None             | 4    | 9%    |
KPIs: Total apps 42 · Custom claims 21 · SCIM provisioning 11 · No SSO configured 4

Applications — enterprise app:
| Application     | SSO method     | Custom claims | SCIM provisioning |
| Salesforce      | SAML           | 6 claims      | Enabled           |
| ServiceNow      | SAML           | 4 claims      | Enabled           |
| Slack           | SAML           | 2 claims      | Enabled           |
| Atlassian Cloud | SAML           | 5 claims      | Quarantined       |
| Box             | OIDC / OAuth   | None          | Not configured    |
| Legacy Intranet | Password-based | None          | Not configured    |

Application Detail — Salesforce:
SSO: SAML · Identifier urn:salesforce:contoso · Reply URL https://contoso.my.salesforce.com/saml/consume · Signing cert expires 2027-03-14
Claims: emailaddress → user.mail (Mapped) · department → user.department (Mapped) · role → ExtractAttribute(user.assignedroles) (Claims mapping policy)
SCIM: Job "Provision Salesforce users" · Status Enabled · Last run 2026-12-14 02:10 UTC · Schema attributes 24 · Scoping rule: userType EQUALS Member
```

---

## 7. Project Structure

```
appdiscovery/
├── .azure/
│   └── project-plan.md
├── Get-EntraEnterpriseAppDiscovery.ps1  ← Single script: Graph sign-in, discovery, JSON and HTML export (functions per concern, detailed comments)
├── ReportTemplate.html                  ← Self-contained viewer (hand-written inline CSS and JS, __APP_DATA__ placeholder)
├── tests/
│   ├── Invoke-Tests.ps1                 ← Plain-assertion test runner (no Pester)
│   └── fixtures/                        ← Sample Graph responses
├── output/                              ← Generated EnterpriseApps.json and EnterpriseApps.html (gitignored)
├── .gitignore
└── README.md
```

---

## 8. Route Definitions

> No HTTP API. The rows below list the script entry point and the report's client-side hash routes.

| # | Method | Path | Description | Request Body | Response Body | Status Codes |
|---|--------|------|-------------|-------------|--------------|-------------|
| 1 | CLI | `./Get-EntraEnterpriseAppDiscovery.ps1` | Run discovery; parameters `-TenantId`, `-OutputPath` | — | `output/EnterpriseApps.json`, `output/EnterpriseApps.html` | exit 0, 1 |
| 2 | VIEW | `#/` | Dashboard summary by sign-in method | — | Rendered view | — |
| 3 | VIEW | `#/apps` | Searchable, filterable application list | — | Rendered view | — |
| 4 | VIEW | `#/apps/{id}` | Application detail with SSO, Claims, and SCIM tabs | — | Rendered view | — |

---

## 9. Next Steps

1. Run **azure-project-scaffold** to execute this plan
2. Run **azure-project-integrate** to wire the frontend to live data, smoke-test the backend, and create the migrations
3. Run **azure-debug-plan** → **azure-debug-generate** for Docker emulators and VS Code debugging
4. Run the **azure-deploy** agent when ready; it uses **azure-app-onboard** for architecture, cost estimation, IaC generation, provisioning, and health verification
