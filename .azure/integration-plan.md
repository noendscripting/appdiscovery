# Integration Plan

Source: `.azure/project-plan.md` (Status: Awaiting Integration)

## Backend (discovery script)
- Project: repo root, single script `Get-EntraEnterpriseAppDiscovery.ps1` (PowerShell 7, Microsoft.Graph.Authentication only)
- Run: `pwsh -NoProfile -File ./Get-EntraEnterpriseAppDiscovery.ps1 [-TenantId <id>] [-OutputPath <dir>] [-MaxApps 10] [-SkipProvisioning]`
- Build: none (script). Syntax check: `[System.Management.Automation.Language.Parser]::ParseFile(...)`
- Tests: `pwsh -NoProfile -File ./tests/Invoke-Tests.ps1` (24 plain-assertion tests, Graph faked via `Invoke-MgGraphRequest` override, fixtures in `tests/fixtures/graph-responses.json`)
- Port / health endpoint: none (CLI, no HTTP server)
- Live smoke test needs an interactive Graph sign-in (scopes: Application.Read.All, Policy.Read.All, Synchronization.Read.All); do not automate sign-in.

## Frontend (report viewer)
- Project: `ReportTemplate.html` (single file, inline CSS/JS, no build step, no dev server)
- Data seam: placeholder `__APP_DATA__` in `<script id="data" type="application/json">`; the script replaces it with the JSON (`<` escaped as `\u003c`) to produce `output/EnterpriseApps.html`
- Mock data to delete: none in the template; there is no mock client. Live wiring = run the script and open `output/EnterpriseApps.html`
- Plan gap to verify: plan Section 6 specifies hash routes (`#/`, `#/apps`, `#/apps/{id}`) with Dashboard / Applications / Detail views; current template uses a list + detail tabs layout and no hash routing
- Preview reference (deleted at wrap-up): Dashboard, Applications, Application Detail mock-ups

## API routes
| # | Method | Path | Notes |
|---|--------|------|-------|
| 1 | CLI | `./Get-EntraEnterpriseAppDiscovery.ps1` | writes `output/EnterpriseApps.json`, `output/EnterpriseApps.html`; exit 0/1 |
| 2 | VIEW | `#/` | Dashboard |
| 3 | VIEW | `#/apps` | Applications list |
| 4 | VIEW | `#/apps/{id}` | Detail: SSO, Claims, SCIM tabs |

## Database
- None. No migrations, no seed data. JSON file is the data store (`output/`, gitignored).

## Shared types
- JSON contract documented in README "JSON structure"; `metadata` + `applications[]` (signIn, claims, provisioning, errors).

## Services
- Microsoft Graph (Entra ID): Essential, read-only, delegated sign-in. No Azure emulators or managed identity needed.
