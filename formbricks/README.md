# Formbricks Assets

`azure-infra-request-form.formbricks.json` is a Formbricks Management API survey payload. It is based on the attached Azure Infra Request Form and adds estimate inputs that the pricing workflow needs.

Use `..\scripts\bootstrap-formbricks.ps1` to download the official Formbricks self-hosting Docker Compose baseline. The generated runtime files are ignored by Git under `formbricks/runtime/`.

Relevant Formbricks docs used for this starter:

- Self-hosting overview: `https://formbricks.com/docs/self-hosting/overview`
- Docker setup: `https://formbricks.com/docs/self-hosting/setup/docker`
- Webhooks: `https://formbricks.com/docs/platform/features/integrations/webhooks`
- Create survey API: `https://formbricks.com/docs/api-reference/management-api--survey/create-survey`
