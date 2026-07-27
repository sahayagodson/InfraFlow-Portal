# Deploy The Azure Request Portal

Suggested project names:

- Cloud Request Portal
- Azure Request Hub
- InfraFlow Portal
- RequestBridge
- Cloud Intake Portal

My recommendation: **InfraFlow Portal**. It is short, neutral, and not tied to any internal organization name.

## What This Deploys

The Bicep template deploys:

- Azure Container Apps for the portal API
- Azure Container Registry for the app image
- Azure Storage Blob and Table resources for request data
- Log Analytics for Container Apps logs
- Managed identity and RBAC for ACR pull and Storage data access

No subscription IDs, tenant names, internal URLs, or mailbox values are included. Replace every placeholder before using it.

## Prerequisites

Install these tools:

- Azure CLI
- Docker
- Node.js 20 or later

Create or prepare these values first:

- Azure subscription ID
- Resource group name
- Azure region
- Microsoft Entra app registration for sign-in
- Entra app roles: `requester`, `platform`, `finance`
- Redirect URI after deployment: `https://<container-app-host>/auth/callback`
- Microsoft Graph `Mail.Send` application permission with admin consent
- Finance and platform team email addresses
- A long random `SESSION_SECRET`
- Formbricks webhook secret, if using Formbricks intake

## One-Go Deployment

Run this from the repository root in PowerShell. Replace the placeholder values first.

```powershell
$subscriptionId = "<subscription-id>"
$resourceGroup = "<resource-group-name>"
$location = "<azure-region>"
$projectName = "reqportal"
$imageTag = "v1"

$tenantId = "<tenant-id>"
$clientId = "<app-registration-client-id>"
$graphMailClientSecret = "<graph-mail-client-secret>"
$sessionSecret = "<long-random-session-secret>"
$formbricksWebhookSecret = "<formbricks-webhook-secret>"
$financeTeamEmail = "finance-team@example.com"
$platformTeamEmail = "platform-team@example.com"
$graphMailSender = "azure-requests@example.com"

az account set --subscription $subscriptionId
az group create --name $resourceGroup --location $location

# First pass creates the Container Registry and a temporary Container App.
$firstDeploy = az deployment group create `
  --resource-group $resourceGroup `
  --template-file .\infra\main.bicep `
  --parameters projectName=$projectName location=$location `
  --parameters entraTenantId=$tenantId entraClientId=$clientId `
  --parameters entraRedirectUri="https://replace-after-first-deploy.example.com/auth/callback" `
  --parameters appBaseUrl="https://replace-after-first-deploy.example.com" `
  --parameters financeTeamEmail=$financeTeamEmail platformTeamEmail=$platformTeamEmail graphMailSenderUserId=$graphMailSender `
  --parameters graphMailClientSecret=$graphMailClientSecret sessionSecret=$sessionSecret formbricksWebhookSecret=$formbricksWebhookSecret `
  --query properties.outputs -o json | ConvertFrom-Json

$acrName = $firstDeploy.containerRegistryName.value
$acrLoginServer = $firstDeploy.containerRegistryLoginServer.value
$containerAppName = $firstDeploy.containerAppName.value
$appHost = $firstDeploy.containerAppFqdn.value
$appBaseUrl = "https://$appHost"
$redirectUri = "$appBaseUrl/auth/callback"
$image = "$acrLoginServer/azure-request-portal:$imageTag"

# Add this redirect URI to the Entra app registration before the second pass.
Write-Host "Add this redirect URI to the Entra app registration: $redirectUri"
Read-Host "Press Enter after the redirect URI is registered"

# Build and push the production image in ACR.
az acr build --registry $acrName --image "azure-request-portal:$imageTag" .\apps\api

# Second pass updates the Container App to the real image and real URL values.
az deployment group create `
  --resource-group $resourceGroup `
  --template-file .\infra\main.bicep `
  --parameters projectName=$projectName location=$location containerImage=$image `
  --parameters entraTenantId=$tenantId entraClientId=$clientId entraRedirectUri=$redirectUri appBaseUrl=$appBaseUrl `
  --parameters financeTeamEmail=$financeTeamEmail platformTeamEmail=$platformTeamEmail graphMailSenderUserId=$graphMailSender `
  --parameters graphMailClientSecret=$graphMailClientSecret sessionSecret=$sessionSecret formbricksWebhookSecret=$formbricksWebhookSecret

az containerapp show --name $containerAppName --resource-group $resourceGroup --query properties.configuration.ingress.fqdn -o tsv
Invoke-RestMethod "$appBaseUrl/health"
```

## Optional Role Group Mapping

If you want Entra security groups to map into portal roles, pass these optional parameters during both deployments:

```powershell
--parameters requesterGroupId="<requester-group-object-id>" platformGroupId="<platform-group-object-id>" financeGroupId="<finance-group-object-id>"
```

Users still need access to the Entra application and the right app role or group membership.

## Update Later

To deploy a new version later, build a new image tag and update the Container App:

```powershell
$imageTag = "v2"
$image = "$acrLoginServer/azure-request-portal:$imageTag"
az acr build --registry $acrName --image "azure-request-portal:$imageTag" .\apps\api
az containerapp update --name $containerAppName --resource-group $resourceGroup --image $image
```

## Keep Private

Do not commit real secrets, tenant IDs, subscription IDs, internal hostnames, or mailbox values. Use placeholders in docs and store real values in a secret store or CI/CD variables.