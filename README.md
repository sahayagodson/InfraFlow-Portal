# Azure Infrastructure Request App

This starter combines self-hosted Formbricks for intake with a small approval API that:

- receives `responseFinished` webhooks from Formbricks
- normalizes the Azure Infra Request Form answers
- creates an Azure Retail Prices based monthly estimate snapshot
- emails Finance with approve/reject links through Microsoft Graph
- exposes a simple portal for request review and approval
- emails the platform team and requester as the workflow moves forward

## Architecture

```mermaid
flowchart LR
  user[Requester] --> formbricks[Self-hosted Formbricks]
  formbricks -- responseFinished webhook --> api[Approval API]
  api --> prices[Azure Retail Prices API]
  api --> store[(JSON request store)]
  api --> finance[Finance email]
  finance --> portal[Approval portal]
  portal --> api
  api --> platform[Platform / delivery team]
```

## First Run

1. Copy `.env.example` to `.env` and update the Finance/platform email addresses.
2. Install and build the approval API:

   ```powershell
   npm install
   npm run build
   ```

3. Start the local approval API:

   ```powershell
   docker compose up --build
   ```

4. Open the approval portal at `http://localhost:7071/requests`.

## Formbricks Setup

Use the helper script to download the official Formbricks Docker Compose baseline into `formbricks/runtime`:

```powershell
.\scripts\bootstrap-formbricks.ps1
```

Then start it:

```powershell
Set-Location .\formbricks\runtime
docker compose up -d
```

Open `http://localhost:3000`, complete the first-user setup, create an API key, and get your Workspace ID.

Create the Azure request survey and webhook:

```powershell
.\scripts\create-formbricks-survey.ps1 `
  -ApiKey "<FORMBRICKS_API_KEY>" `
  -WorkspaceId "<WORKSPACE_ID>"
```

For local Docker Desktop testing, the webhook URL defaults to `http://host.docker.internal:7071/webhooks/formbricks`. The bootstrap script enables `DANGEROUSLY_ALLOW_WEBHOOK_INTERNAL_URLS=1` in the local Formbricks `.env`; keep that setting only for trusted local/self-hosted testing.

After the webhook is created, copy its signing secret into `.env` as `FORMBRICKS_WEBHOOK_SECRET` and set `REQUIRE_FORMBRICKS_SIGNATURE=true` before using the workflow beyond local testing.

## Cost Estimate Notes

The estimator calls the public Azure Retail Prices API. It records the meter, currency, unit price, and fallback assumptions used at request time. This is a request-time estimate, not a bill or budget commitment. Later versions should add Cost Management Query/Forecast APIs for actual-vs-estimate reporting once resources exist.

## Email Notifications

The API sends workflow notifications through Microsoft Graph only. There is no local SMTP or Mailpit fallback.

To use an Entra app registration for mail:

1. In Microsoft Entra ID, open the portal app registration or create a daemon/service app registration for notifications.
2. Add Microsoft Graph application permission `Mail.Send` and grant admin consent.
3. Create a client secret for local testing, or use a managed secret store such as Azure Key Vault for deployed environments.
4. Set these values in `.env` before testing workflow notifications:

  ```ini
  GRAPH_MAIL_TENANT_ID=<tenant-id>
  GRAPH_MAIL_CLIENT_ID=<app-registration-client-id>
  GRAPH_MAIL_CLIENT_SECRET=<client-secret-value>
  GRAPH_MAIL_SENDER_USER_ID=<mailbox-upn-or-user-id>
  GRAPH_MAIL_ENDPOINT=https://graph.microsoft.com
  ```

`GRAPH_MAIL_SENDER_USER_ID` is the mailbox that sends the message, for example `azure-requests@contoso.com`. The configured app registration must be allowed to send as that mailbox. Keep `FINANCE_TEAM_EMAIL`, `PLATFORM_TEAM_EMAIL`, and `REQUEST_FROM_EMAIL` set for recipient and SMTP fallback behavior.
`FINANCE_TEAM_EMAIL` and `PLATFORM_TEAM_EMAIL` control the team recipients. Requester emails come from the signed-in Entra account for portal submissions, or from the submitted `requester_email` / `project_owner_email` field for webhook submissions.

## Form Template

The template in `formbricks/azure-infra-request-form.formbricks.json` includes all fields from the attached Microsoft Forms export, plus a short `Azure Estimate Inputs` section. Those added fields are required for automatic pricing because the original form says whether Azure resources are required but does not capture SKU, quantity, region, storage, runtime, or egress assumptions.
