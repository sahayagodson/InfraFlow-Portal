param(
  [string]$TargetPath = ".\formbricks\runtime",
  [string]$WebAppUrl = "http://localhost:3000"
)

$ErrorActionPreference = "Stop"

function New-RandomHex([int]$Bytes = 32) {
  $buffer = New-Object byte[] $Bytes
  [System.Security.Cryptography.RandomNumberGenerator]::Fill($buffer)
  return [System.BitConverter]::ToString($buffer).Replace("-", "").ToLowerInvariant()
}

New-Item -ItemType Directory -Force -Path $TargetPath | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $TargetPath "cube\schema") | Out-Null

$files = @(
  @{ Url = "https://raw.githubusercontent.com/formbricks/formbricks/stable/docker/docker-compose.yml"; Out = "docker-compose.yml" },
  @{ Url = "https://raw.githubusercontent.com/formbricks/formbricks/stable/docker/cube/cube.js"; Out = "cube\cube.js" },
  @{ Url = "https://raw.githubusercontent.com/formbricks/formbricks/stable/docker/cube/schema/FeedbackRecords.js"; Out = "cube\schema\FeedbackRecords.js" }
)

foreach ($file in $files) {
  Invoke-WebRequest -Uri $file.Url -OutFile (Join-Path $TargetPath $file.Out)
}

$envPath = Join-Path $TargetPath ".env"
if (-not (Test-Path $envPath)) {
  @"
WEBAPP_URL=$WebAppUrl
NEXTAUTH_URL=$WebAppUrl
NEXTAUTH_SECRET=$(New-RandomHex 32)
ENCRYPTION_KEY=$(New-RandomHex 32)
CRON_SECRET=$(New-RandomHex 32)
HUB_API_KEY=$(New-RandomHex 32)
CUBEJS_API_SECRET=$(New-RandomHex 32)
CUBEJS_JWT_ISSUER=formbricks-web
CUBEJS_JWT_AUDIENCE=formbricks-cube
DANGEROUSLY_ALLOW_WEBHOOK_INTERNAL_URLS=1
"@ | Set-Content -Path $envPath -Encoding utf8NoBOM
}

Write-Host "Formbricks Docker files are ready in $TargetPath"
Write-Host "Next: cd $TargetPath; docker compose config; docker compose up -d"
