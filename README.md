# ITSM CSP Monthly Report

A local web app that pulls Zendesk data for a selected customer (Organization) and generates a **Word (.docx)** monthly report with metrics, charts, and AI-written insights (Azure OpenAI).

## Features

- Customer dropdown populated from your Zendesk **Organizations**
- Monthly report with:
  - Ticket volume (created / solved / open)
  - Avg. first response & resolution time
  - SLA compliance (approximated against configurable targets)
  - CSAT (satisfaction ratings)
  - Breakdown by priority and type (tables + charts)
  - AI-generated Executive Summary, Trends, and Recommendations

## Prerequisites

- [Node.js](https://nodejs.org/) 18+ (uses ES modules and `--watch`)

## Setup

1. Install dependencies:

   ```powershell
   npm install
   ```

2. Copy the environment template and fill in your credentials:

   ```powershell
   Copy-Item .env.example .env
   ```

3. Edit `.env` (see credential guide below), then start the app:

   ```powershell
   npm start
   ```

4. Open http://localhost:3000, pick a customer and month, and click **Generate Report**.

## Finding your Zendesk credentials

You need three values:

- **`ZENDESK_SUBDOMAIN`** — from your Zendesk URL. If you log in at
  `https://acme.zendesk.com`, the subdomain is `acme`.
- **`ZENDESK_EMAIL`** — the email address of a Zendesk **agent/admin** account.
- **`ZENDESK_API_TOKEN`** — create one at:
  **Admin Center → Apps and integrations → APIs → Zendesk API**, enable
  **Token access**, then **Add API token** and copy it (shown only once).

Authentication uses Basic auth in the form `email/token:APITOKEN`, which the app
builds automatically from the three values above.

> If the "identifier" you already have is an **OAuth access token** instead of an
> API token, let us know — the client can be switched to `Authorization: Bearer`.

## Azure OpenAI credentials

Set these in `.env`:

- **`AZURE_OPENAI_ENDPOINT`** — e.g. `https://your-resource.openai.azure.com`
- **`AZURE_OPENAI_KEY`** — the resource key
- **`AZURE_OPENAI_DEPLOYMENT`** — your deployment name (e.g. `gpt-4o`)
- **`AZURE_OPENAI_API_VERSION`** — defaults to `2024-08-01-preview`

If Azure OpenAI is not configured, the report still generates using a
deterministic template summary instead of AI narrative.

## SLA targets

Native SLA-policy breach data depends on your Zendesk plan. This app approximates
SLA compliance by comparing response/resolution times to configurable targets:

- `SLA_FIRST_RESPONSE_TARGET_MINUTES` (default 60)
- `SLA_RESOLUTION_TARGET_MINUTES` (default 1440 = 24h)

## Microsoft 365 Service Health

The **Microsoft Service Health** tab lists services that are not fully operational
and any unresolved incidents/advisories for your own tenant. It polls Microsoft
Graph and auto-refreshes every 10 minutes.

No client secret is used — the tenant blocks them, and none is needed:

- **In Azure** the App Service **system-assigned managed identity** is used.
- **Locally** the account from `az login` is used.
- **`MS_HEALTH_MOCK=1`** shows representative sample data instead, for UI work or
  when the signed-in CLI account has no access.

### Granting the managed identity access

Enable **App Service → Identity → System assigned → On** and copy the
**Object (principal) ID**. The Graph app role can't be assigned from the portal,
so run this once as an admin:

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser   # first time only
Connect-MgGraph -Scopes 'AppRoleAssignment.ReadWrite.All','Application.Read.All'

$miObjectId = '<Object (principal) ID from App Service Identity>'
$graph = Get-MgServicePrincipal -Filter "appId eq '00000003-0000-0000-c000-000000000000'"
$role  = $graph.AppRole | Where-Object {
  $_.Value -eq 'ServiceHealth.Read.All' -and $_.AllowedMemberTypes -contains 'Application'
}

New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $miObjectId `
  -PrincipalId $miObjectId -ResourceId $graph.Id -AppRoleId $role.Id
```

Role assignments can take a few minutes to propagate; restart the app if the
first request still returns a permission error.

If none of the above is available, the tab loads and reports what is missing;
the rest of the app is unaffected.

## Project structure

```
src/
  server.js         Express app + API routes
  zendesk.js        Zendesk API client & data fetchers
  metrics.js        Metric calculations
  insights.js       Report narrative generation
  charts.js         Chart PNG rendering
  report.js         Word (.docx) builder
  serviceHealth.js  Microsoft 365 service health (Microsoft Graph)
public/
  index.html    Web UI (customer dropdown + month picker)
```

## Notes

- Reports are streamed directly to the browser as a download; nothing is stored
  server-side.
- `.env` and `node_modules/` are git-ignored.
