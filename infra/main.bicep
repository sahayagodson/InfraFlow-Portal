targetScope = 'resourceGroup'

@description('Short lowercase project name used in resource names. Use letters and numbers only.')
@minLength(3)
@maxLength(12)
param projectName string

@description('Azure region for all resources.')
param location string = resourceGroup().location

@description('Container image to run. Use a public placeholder for first deployment, then update to the ACR image after the image is built.')
param containerImage string = 'mcr.microsoft.com/azuredocs/containerapps-helloworld:latest'

@description('Application base URL. Use a temporary URL for the first deployment, then redeploy with the Container App FQDN or your custom domain.')
param appBaseUrl string = 'https://replace-after-first-deploy.example.com'

@description('Microsoft Entra tenant ID used by the portal sign-in app registration.')
param entraTenantId string

@description('Microsoft Entra application client ID used by the portal sign-in app registration.')
param entraClientId string

@description('Redirect URI registered on the Entra application, usually https://<host>/auth/callback.')
param entraRedirectUri string

@description('Finance team mailbox or distribution list for approval notifications.')
param financeTeamEmail string

@description('Platform team mailbox or distribution list for delivery notifications.')
param platformTeamEmail string

@description('Mailbox user principal name or user ID used to send Microsoft Graph mail.')
param graphMailSenderUserId string

@secure()
@description('Microsoft Graph mail client secret. Prefer Key Vault or your CI/CD secret store for production.')
param graphMailClientSecret string

@secure()
@description('Random session secret, at least 16 characters.')
param sessionSecret string

@secure()
@description('Formbricks webhook signing secret. Leave empty only for initial setup without Formbricks.')
param formbricksWebhookSecret string = ''

@description('Optional Entra group object ID that maps users to the requester role.')
param requesterGroupId string = ''

@description('Optional Entra group object ID that maps users to the platform role.')
param platformGroupId string = ''

@description('Optional Entra group object ID that maps users to the finance role.')
param financeGroupId string = ''

@description('Tags applied to deployed resources.')
param tags object = {
  workload: 'azure-request-portal'
}

var normalizedProjectName = toLower(projectName)
var uniqueSuffix = take(uniqueString(resourceGroup().id, normalizedProjectName), 6)
var acrName = replace('acr${normalizedProjectName}${uniqueSuffix}', '-', '')
var storageName = replace('st${normalizedProjectName}${uniqueSuffix}', '-', '')
var workspaceName = 'law-${normalizedProjectName}-${uniqueSuffix}'
var containerAppEnvironmentName = 'cae-${normalizedProjectName}-${uniqueSuffix}-env'
var containerAppName = 'ca-${normalizedProjectName}-${uniqueSuffix}'
var containerName = 'approval-api'
var blobContainerName = 'portal-requests'
var tableName = 'RequestIndex'
var appPort = 7071

resource workspace 'Microsoft.OperationalInsights/workspaces@2025-02-01' = {
  name: workspaceName
  location: location
  tags: tags
  properties: {
    sku: {
      name: 'PerGB2018'
    }
    retentionInDays: 30
    features: {
      enableLogAccessUsingOnlyResourcePermissions: true
    }
  }
}

resource registry 'Microsoft.ContainerRegistry/registries@2023-06-01-preview' = {
  name: acrName
  location: location
  tags: tags
  sku: {
    name: 'Standard'
  }
  properties: {
    adminUserEnabled: false
    anonymousPullEnabled: false
    publicNetworkAccess: 'Enabled'
    policies: {
      azureADAuthenticationAsArmPolicy: {
        status: 'enabled'
      }
    }
  }
}

resource storage 'Microsoft.Storage/storageAccounts@2024-01-01' = {
  name: storageName
  location: location
  tags: tags
  sku: {
    name: 'Standard_LRS'
  }
  kind: 'StorageV2'
  properties: {
    allowBlobPublicAccess: false
    allowSharedKeyAccess: false
    defaultToOAuthAuthentication: true
    minimumTlsVersion: 'TLS1_2'
    supportsHttpsTrafficOnly: true
  }
}

resource blobService 'Microsoft.Storage/storageAccounts/blobServices@2024-01-01' = {
  parent: storage
  name: 'default'
  properties: {
    containerDeleteRetentionPolicy: {
      enabled: true
      days: 7
    }
    deleteRetentionPolicy: {
      enabled: true
      days: 7
    }
  }
}

resource requestContainer 'Microsoft.Storage/storageAccounts/blobServices/containers@2024-01-01' = {
  parent: blobService
  name: blobContainerName
  properties: {
    publicAccess: 'None'
  }
}

resource tableService 'Microsoft.Storage/storageAccounts/tableServices@2024-01-01' = {
  parent: storage
  name: 'default'
}

resource requestTable 'Microsoft.Storage/storageAccounts/tableServices/tables@2024-01-01' = {
  parent: tableService
  name: tableName
}

resource environment 'Microsoft.App/managedEnvironments@2024-10-02-preview' = {
  name: containerAppEnvironmentName
  location: location
  tags: tags
  properties: {
    appLogsConfiguration: {
      destination: 'log-analytics'
      logAnalyticsConfiguration: {
        customerId: workspace.properties.customerId
        sharedKey: workspace.listKeys().primarySharedKey
      }
    }
  }
}

resource containerApp 'Microsoft.App/containerApps@2025-01-01' = {
  name: containerAppName
  location: location
  tags: tags
  identity: {
    type: 'SystemAssigned'
  }
  properties: {
    managedEnvironmentId: environment.id
    configuration: {
      activeRevisionsMode: 'Single'
      ingress: {
        external: true
        allowInsecure: false
        targetPort: appPort
        transport: 'auto'
        traffic: [
          {
            latestRevision: true
            weight: 100
          }
        ]
      }
      registries: [
        {
          server: registry.properties.loginServer
          identity: 'system'
        }
      ]
      secrets: [
        {
          name: 'session-secret'
          value: sessionSecret
        }
        {
          name: 'graph-mail-client-secret'
          value: graphMailClientSecret
        }
        {
          name: 'formbricks-webhook-secret'
          value: formbricksWebhookSecret
        }
      ]
    }
    template: {
      containers: [
        {
          name: containerName
          image: containerImage
          env: [
            {
              name: 'PORT'
              value: '${appPort}'
            }
            {
              name: 'APP_BASE_URL'
              value: appBaseUrl
            }
            {
              name: 'REQUEST_STORAGE_BACKEND'
              value: 'azure'
            }
            {
              name: 'AZURE_STORAGE_ACCOUNT_NAME'
              value: storage.name
            }
            {
              name: 'AZURE_STORAGE_BLOB_CONTAINER'
              value: blobContainerName
            }
            {
              name: 'AZURE_STORAGE_TABLE_NAME'
              value: tableName
            }
            {
              name: 'AUTH_ENABLED'
              value: 'true'
            }
            {
              name: 'ENTRA_TENANT_ID'
              value: entraTenantId
            }
            {
              name: 'ENTRA_CLIENT_ID'
              value: entraClientId
            }
            {
              name: 'ENTRA_REDIRECT_URI'
              value: entraRedirectUri
            }
            {
              name: 'FINANCE_TEAM_EMAIL'
              value: financeTeamEmail
            }
            {
              name: 'PLATFORM_TEAM_EMAIL'
              value: platformTeamEmail
            }
            {
              name: 'GRAPH_MAIL_TENANT_ID'
              value: entraTenantId
            }
            {
              name: 'GRAPH_MAIL_CLIENT_ID'
              value: entraClientId
            }
            {
              name: 'GRAPH_MAIL_CLIENT_SECRET'
              secretRef: 'graph-mail-client-secret'
            }
            {
              name: 'GRAPH_MAIL_SENDER_USER_ID'
              value: graphMailSenderUserId
            }
            {
              name: 'GRAPH_MAIL_ENDPOINT'
              value: 'https://graph.microsoft.com'
            }
            {
              name: 'FORMBRICKS_WEBHOOK_SECRET'
              secretRef: 'formbricks-webhook-secret'
            }
            {
              name: 'REQUIRE_FORMBRICKS_SIGNATURE'
              value: 'true'
            }
            {
              name: 'SESSION_SECRET'
              secretRef: 'session-secret'
            }
            {
              name: 'DEFAULT_AZURE_REGION'
              value: location
            }
            {
              name: 'AAD_REQUESTER_GROUP_ID'
              value: requesterGroupId
            }
            {
              name: 'AAD_PLATFORM_GROUP_ID'
              value: platformGroupId
            }
            {
              name: 'AAD_FINANCE_GROUP_ID'
              value: financeGroupId
            }
          ]
          resources: {
            cpu: json('0.5')
            memory: '1Gi'
          }
          probes: [
            {
              type: 'Liveness'
              httpGet: {
                path: '/health'
                port: appPort
              }
              initialDelaySeconds: 15
              periodSeconds: 30
            }
            {
              type: 'Readiness'
              httpGet: {
                path: '/health'
                port: appPort
              }
              initialDelaySeconds: 5
              periodSeconds: 15
            }
          ]
        }
      ]
      scale: {
        minReplicas: 1
        maxReplicas: 3
      }
    }
  }
}

var acrPullRoleDefinitionId = subscriptionResourceId('Microsoft.Authorization/roleDefinitions', '7f951dda-4ed3-4680-a7ca-43fe172d538d')
var storageBlobDataContributorRoleDefinitionId = subscriptionResourceId('Microsoft.Authorization/roleDefinitions', 'ba92f5b4-2d11-453d-a403-e96b0029c9fe')
var storageTableDataContributorRoleDefinitionId = subscriptionResourceId('Microsoft.Authorization/roleDefinitions', '0a9a7e1f-b9d0-4cc4-a60d-0319b160aaa3')

resource acrPullAssignment 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  name: guid(registry.id, containerApp.name, acrPullRoleDefinitionId)
  scope: registry
  properties: {
    principalId: containerApp.identity.principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: acrPullRoleDefinitionId
  }
}

resource blobDataAssignment 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  name: guid(storage.id, containerApp.name, storageBlobDataContributorRoleDefinitionId)
  scope: storage
  properties: {
    principalId: containerApp.identity.principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: storageBlobDataContributorRoleDefinitionId
  }
}

resource tableDataAssignment 'Microsoft.Authorization/roleAssignments@2022-04-01' = {
  name: guid(storage.id, containerApp.name, storageTableDataContributorRoleDefinitionId)
  scope: storage
  properties: {
    principalId: containerApp.identity.principalId
    principalType: 'ServicePrincipal'
    roleDefinitionId: storageTableDataContributorRoleDefinitionId
  }
}

output containerAppName string = containerApp.name
output containerAppFqdn string = containerApp.properties.configuration.ingress.fqdn
output containerRegistryName string = registry.name
output containerRegistryLoginServer string = registry.properties.loginServer
output storageAccountName string = storage.name
output redirectUri string = 'https://${containerApp.properties.configuration.ingress.fqdn}/auth/callback'
