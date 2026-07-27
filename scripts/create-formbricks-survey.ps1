param(
  [Parameter(Mandatory = $true)] [string]$ApiKey,
  [Parameter(Mandatory = $true)] [string]$WorkspaceId,
  [string]$BaseUrl = "http://localhost:3000",
  [string]$WebhookUrl = "http://host.docker.internal:7071/webhooks/formbricks"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$templatePath = Join-Path $root "formbricks\azure-infra-request-form.formbricks.json"

$survey = Get-Content $templatePath -Raw | ConvertFrom-Json -Depth 100
$survey.workspaceId = $WorkspaceId

$headers = @{ "x-api-key" = $ApiKey }
$surveyResponse = Invoke-RestMethod `
  -Method Post `
  -Uri "$BaseUrl/api/v1/management/surveys" `
  -Headers $headers `
  -ContentType "application/json" `
  -Body ($survey | ConvertTo-Json -Depth 100)

$surveyId = $surveyResponse.data.id
Write-Host "Created Formbricks survey: $surveyId"

$webhookBody = @{
  name = "Azure Infra Request workflow"
  url = $WebhookUrl
  triggers = @("responseFinished")
  surveyIds = @($surveyId)
}

$webhookResponse = Invoke-RestMethod `
  -Method Post `
  -Uri "$BaseUrl/api/v1/webhooks" `
  -Headers $headers `
  -ContentType "application/json" `
  -Body ($webhookBody | ConvertTo-Json -Depth 20)

Write-Host "Created webhook: $($webhookResponse.data.id)"
Write-Host "Copy the webhook signing secret from Formbricks into .env as FORMBRICKS_WEBHOOK_SECRET."
