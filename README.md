# InfraFlow Portal

A self-hosted Azure infrastructure intake, estimation, approval, and delivery portal built with Node.js, TypeScript, and Express — deployed to Azure Container Apps with Bicep.

![InfraFlow Portal — Finance approval queue](docs/infraflow-portal-screenshot.png)

---

## Features

### Role-based workspaces
- **Requester** — submit new Azure infrastructure requests, choose the estimate path, and track progress end to end.
- **Platform team** — complete cost estimates for requesters who need help, then manage a multi-stage delivery pipeline after finance approval.
- **Finance team** — review estimated monthly spend and approve or reject requests, with an optional comment recorded on the decision.

### Dual intake paths
- **Native portal form** — requesters fill in a structured form directly in the portal; the request is created and the estimate workflow begins immediately.
- **Formbricks webhook** — a `responseFinished` webhook from a self-hosted Formbricks survey is normalised into the same request shape, supporting existing survey-based intake flows.

### Cost estimation
- **Azure Retail Prices API** — the portal queries the public Azure Retail Prices API and generates a line-by-line monthly estimate from the form answers, recording meter names, regions, and unit prices at submission time.
- **Azure Pricing Calculator import** — requesters or the platform team can upload a CSV or Excel export from the Azure Pricing Calculator to replace or supplement the auto-generated estimate.
- **Estimate-path choice** — after submitting a request the requester chooses between completing the estimate themselves or asking the platform team for help, which routes the request to the platform estimate queue.

### Multi-stage workflow
Requests move through these statuses in order:

`estimate_choice` → `estimate_required` / `estimate_help_required` → `pending_finance` → `finance_approved` / `finance_rejected`

After finance approval, the platform team drives delivery:

`platform_delivery_estimate` → `waiting_cyber_approval` → `firewall_request` → `ado_setup` → `monitoring_setup` → `delivered`

Each transition sends a Microsoft Graph email notification to the relevant team and the original requester.

### Request management
- **Withdraw** — requesters and the platform team can withdraw a request at any pre-delivery stage. The request is kept with a `withdrawn` status so the audit trail is preserved.
- **Delete** — the platform team can hard-delete draft submissions that should not be retained.
- **Edit** — submission details can be updated by the requester or platform team while the request is still in early stages.

### Authentication and authorisation
- Microsoft Entra ID single sign-on via MSAL.js with redirect flow.
- Three app roles: `requester`, `platform`, `finance` — assignable directly or via Entra security group IDs set in environment variables.
- Role-scoped views: requesters see only their own submissions; platform and finance teams see all requests.
- CSRF protection with per-session tokens compared using `crypto.timingSafeEqual`.
- Per-response CSP nonces on all inline scripts and styles; `X-Frame-Options`, `X-Content-Type-Options`, HSTS, and other security headers are set on every response.

### Storage
- **Azure Blob + Table Storage** (production) — request metadata is stored in Azure Table Storage and attachments in Blob Storage, accessed via `DefaultAzureCredential` (managed identity; no secrets in the container).
- **Local file store** (development) — a flat `requests.json` file under `DATA_DIR` is used when `REQUEST_STORAGE_BACKEND=file`, so no Azure account is needed for local development or testing.

### Infrastructure
- `Dockerfile` for the Node.js 20 API container.
- `docker-compose.yml` for local development.
- Bicep template under `infra/` that provisions Azure Container Apps, Azure Container Registry, Azure Storage (Blob + Table), Log Analytics workspace, managed identity, and RBAC role assignments in a single deployment.

---

## Architecture

### Azure infrastructure

All resources are provisioned by `infra/main.bicep`. The Container App uses a **system-assigned managed identity** to pull its image from ACR and read/write Storage — no connection strings or shared keys are stored in the container environment.

```mermaid
flowchart TB
    browser["User Browser\nHTTPS"]

    subgraph azure["Azure — Resource Group"]
        subgraph cae["Container Apps Environment"]
            ca["Container App\nNode.js 20 · TypeScript\n1–3 replicas  ·  /health probe\nSystem-assigned managed identity"]
        end
        law["Log Analytics Workspace\nConsole + HTTP logs · 30-day retention"]
        acr["Azure Container Registry  (Standard)\nAAD pull only — admin user disabled"]
        subgraph stor["Azure Storage Account\nOAuth-only · no shared key · TLS 1.2+"]
            blob["Blob Container\nportal-requests\nSoft-delete: 7 days"]
            table["Table\nRequestIndex"]
        end
    end

    entra["Microsoft Entra ID\nOIDC sign-in\nApp roles: requester / platform / finance"]
    graph_api["Microsoft Graph\nMail.Send permission\nWorkflow email notifications"]
    prices_api["Azure Retail Prices API\nPublic · no auth required"]

    browser -->|"HTTPS"| ca
    ca -->|"ACR Pull role\npull container image"| acr
    ca -->|"Storage Blob Data Contributor\nrequest attachments"| blob
    ca -->|"Storage Table Data Contributor\nrequest metadata index"| table
    cae -.->|"app + HTTP logs"| law
    ca <-->|"OIDC sign-in\nid_token validation"| entra
    ca -->|"Mail.Send\napplication permission"| graph_api
    ca -->|"retail price lookup\nno auth"| prices_api
```

### Request lifecycle

A request moves through a defined sequence of statuses from intake to delivery. Finance approval is the central gate — the platform delivery pipeline only starts after spend is approved.

```mermaid
flowchart TD
    START(["New request\nPortal form  or  Formbricks webhook"])
    START --> EC

    EC["estimate_choice\nRequester selects an estimation path"]

    EC -->|"Ask platform team"| EHR
    EC -->|"I will do it myself"| ER

    EHR["estimate_help_required\nPlatform team builds\nthe cost estimate"]
    ER["estimate_required\nRequester uploads an Azure Pricing\nCalculator file or fills the estimate form"]

    EHR -->|"Platform submits — Finance notified"| PF
    ER -->|"Requester submits — Finance notified"| PF

    PF["pending_finance\nFinance reviews the estimated\nmonthly spend"]

    PF -->|"Finance rejects\nRequester notified"| FREJ
    PF -->|"Finance approves\nPlatform + requester notified"| PDE

    FREJ(["finance_rejected"])

    PDE["platform_delivery_estimate\nPlatform records expected\ndelivery date and notes"]
    PDE --> WCA

    WCA["waiting_cyber_approval\nCyber / security review"]
    WCA --> FWQ{Firewall\nneeded?}

    FWQ -->|"Yes — private network access"| FWR
    FWQ -->|"Not required — skip"| ADO

    FWR["firewall_request\nFirewall rules raised\nand completed by platform"]
    FWR --> ADO

    ADO["ado_setup\nAzure DevOps project\nand pipelines configured"]
    ADO --> MON

    MON["monitoring_setup\nAzure Monitor alerts\nand dashboards configured"]
    MON -->|"Requester notified"| DEL

    DEL(["delivered"])

    EC -.->|"Withdraw\nrequester or platform"| WD
    EHR -.->|"Withdraw"| WD
    ER -.->|"Withdraw"| WD
    PF -.->|"Withdraw"| WD
    WD(["withdrawn\nStatus preserved for audit"])

    style FREJ fill:#fca5a5,stroke:#dc2626,color:#111
    style DEL  fill:#86efac,stroke:#16a34a,color:#111
    style WD   fill:#fde68a,stroke:#d97706,color:#111
```

---

## Quick start (local)

```powershell
# 1. Clone and install
git clone https://github.com/sahayagodson/InfraFlow-Portal.git
cd InfraFlow-Portal
npm install

# 2. Create your env file
Copy-Item .env.example .env
# Edit .env and set at minimum:
#   AUTH_ENABLED=false          (skip Entra SSO for local testing)
#   REQUEST_STORAGE_BACKEND=file

# 3. Build and start
npm run build
docker compose up --build
```

Open `http://localhost:7071/requester` in your browser. With `AUTH_ENABLED=false` all role guards are bypassed and you can use all three workspaces without an Entra account.

To run without Docker:

```powershell
$env:AUTH_ENABLED='false'
$env:REQUEST_STORAGE_BACKEND='file'
npm --workspace apps/api run dev
```

---

## Authentication setup (Microsoft Entra ID)

1. Register an application in Microsoft Entra ID.
2. Under **Authentication**, add a web redirect URI: `https://<your-host>/auth/callback`.
3. Under **App roles**, create three roles with values `requester`, `platform`, and `finance`, then assign users or groups to each.
4. Set the following in `.env`:

```ini
AUTH_ENABLED=true
ENTRA_TENANT_ID=<your-tenant-id>
ENTRA_CLIENT_ID=<your-client-id>
ENTRA_REDIRECT_URI=https://<your-host>/auth/callback
APP_BASE_URL=https://<your-host>

# Optional: map Entra security group object IDs to roles
AAD_REQUESTER_GROUP_ID=<group-object-id>
AAD_PLATFORM_GROUP_ID=<group-object-id>
AAD_FINANCE_GROUP_ID=<group-object-id>
```

---

## Email notifications (Microsoft Graph)

Notifications are sent through Microsoft Graph only — there is no SMTP fallback.

1. Add the `Mail.Send` **application** permission to your app registration and grant admin consent.
2. Create a client secret (or use a managed identity secret store for production).
3. Set these values in `.env`:

```ini
GRAPH_MAIL_TENANT_ID=<tenant-id>
GRAPH_MAIL_CLIENT_ID=<app-registration-client-id>
GRAPH_MAIL_CLIENT_SECRET=<client-secret-value>
GRAPH_MAIL_SENDER_USER_ID=<sender-mailbox-upn-or-user-id>
GRAPH_MAIL_ENDPOINT=https://graph.microsoft.com

FINANCE_TEAM_EMAIL=finance@example.com
PLATFORM_TEAM_EMAIL=platform@example.com
```

`GRAPH_MAIL_SENDER_USER_ID` is the mailbox used as the sender, for example `azure-requests@contoso.com`. The app registration must have `Mail.Send` permission scoped to that mailbox or the entire tenant.

---

## Formbricks intake (optional)

A self-hosted Formbricks survey can route completed responses into the portal via webhook.

```powershell
# Bootstrap the Formbricks local environment
.\scripts\bootstrap-formbricks.ps1

Set-Location .\formbricks\runtime
docker compose up -d
```

Open `http://localhost:3000`, complete the first-user setup, create an API key, then create the survey and webhook:

```powershell
.\scripts\create-formbricks-survey.ps1 `
  -ApiKey "<FORMBRICKS_API_KEY>" `
  -WorkspaceId "<WORKSPACE_ID>"
```

The survey template is in `formbricks/azure-infra-request-form.formbricks.json`. For local Docker testing the webhook URL defaults to `http://host.docker.internal:7071/webhooks/formbricks`; the bootstrap script enables `DANGEROUSLY_ALLOW_WEBHOOK_INTERNAL_URLS=1` — keep that only for trusted local or self-hosted testing.

---

## Azure deployment

See [DEPLOYMENT.md](DEPLOYMENT.md) for a one-command Bicep deployment that provisions all required Azure resources.
