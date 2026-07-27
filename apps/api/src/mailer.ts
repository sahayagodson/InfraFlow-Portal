import { config } from "./config.js";
import type { AzureInfraRequest } from "./types.js";

type MailMessage = {
  to: string;
  subject: string;
  html: string;
};

type GraphAccessToken = {
  accessToken: string;
  expiresAt: number;
};

type GraphMailConfig = {
  endpoint: string;
  tenantId: string;
  clientId: string;
  clientSecret: string;
  senderUserId: string;
};

type EmailDetail = {
  label: string;
  value: string;
};

type EmailTemplate = {
  eyebrow: string;
  title: string;
  intro: string;
  status?: string;
  details: EmailDetail[];
  actionLabel: string;
  actionUrl: string;
  note?: string;
};

export class Mailer {
  private graphToken?: GraphAccessToken;

  private readonly graphConfig = config.GRAPH_MAIL_CLIENT_SECRET && config.GRAPH_MAIL_SENDER_USER_ID
    ? {
        endpoint: config.GRAPH_MAIL_ENDPOINT.replace(/\/$/, ""),
        tenantId: config.GRAPH_MAIL_TENANT_ID ?? config.ENTRA_TENANT_ID,
        clientId: config.GRAPH_MAIL_CLIENT_ID ?? config.ENTRA_CLIENT_ID,
        clientSecret: config.GRAPH_MAIL_CLIENT_SECRET,
        senderUserId: config.GRAPH_MAIL_SENDER_USER_ID
      }
    : undefined;

  async sendPlatformNewRequest(request: AzureInfraRequest): Promise<void> {
    const actionUrl = appUrl(`/platform/requests/${request.id}`);
    await this.send({
      to: config.PLATFORM_TEAM_EMAIL,
      subject: `New Azure request submitted: ${request.projectName}`,
      html: renderEmail({
        eyebrow: "Platform action",
        title: "New Azure infrastructure request",
        intro: "A requester submitted a new Azure infrastructure request. Review the business details, confirm the estimate path, and move it to the next owner.",
        status: statusLabelFor(request.status),
        details: requestDetails(request),
        actionLabel: "Open request",
        actionUrl
      })
    });
  }

  async sendRequesterSubmissionConfirmation(request: AzureInfraRequest): Promise<void> {
    const requesterEmail = requesterEmailFor(request);
    if (!requesterEmail) {
      console.log("Requester submission email not sent because no requester email is stored", { requestId: request.id });
      return;
    }

    const actionUrl = appUrl(`/requester/requests/${request.id}`);
    await this.send({
      to: requesterEmail,
      subject: `Submitted: ${request.projectName}`,
      html: renderEmail({
        eyebrow: "Request received",
        title: "Your Azure request is in the queue",
        intro: "We received your request and notified the platform team. You can track the current status from the portal.",
        status: statusLabelFor(request.status),
        details: compactRequestDetails(request),
        actionLabel: "View status",
        actionUrl
      })
    });
  }

  async sendRequesterStatusUpdate(request: AzureInfraRequest, message?: string): Promise<void> {
    const requesterEmail = requesterEmailFor(request);
    if (!requesterEmail) {
      console.log("Requester status email not sent because no requester email is stored", { requestId: request.id, status: request.status });
      return;
    }

    const actionUrl = appUrl(`/requester/requests/${request.id}`);
    await this.send({
      to: requesterEmail,
      subject: `Status update: ${request.projectName}`,
      html: renderEmail({
        eyebrow: "Status update",
        title: "Your Azure request moved forward",
        intro: message ?? "The request status changed. Open the portal for the latest details and next steps.",
        status: statusLabelFor(request.status),
        details: statusUpdateDetails(request),
        actionLabel: "View status",
        actionUrl
      })
    });
  }

  async sendFinanceApproval(request: AzureInfraRequest): Promise<void> {
    const actionUrl = appUrl(`/requests/${request.id}`);
    await this.send({
      to: config.FINANCE_TEAM_EMAIL,
      subject: `Finance approval needed: ${request.projectName}`,
      html: renderEmail({
        eyebrow: "Finance approval",
        title: "Azure estimate ready for decision",
        intro: "The request has an Azure estimate attached and is waiting for a finance decision.",
        status: statusLabelFor(request.status),
        details: [...requestDetails(request), { label: "Monthly estimate", value: monthlyEstimateText(request) }],
        actionLabel: "Review decision",
        actionUrl
      })
    });
  }

  async sendPlatformEstimateHelp(request: AzureInfraRequest): Promise<void> {
    const actionUrl = appUrl(`/platform/requests/${request.id}`, "estimate");
    await this.send({
      to: config.PLATFORM_TEAM_EMAIL,
      subject: `Cost estimate help needed: ${request.projectName}`,
      html: renderEmail({
        eyebrow: "Estimate help",
        title: "Platform estimate support requested",
        intro: "The requester asked for help. Platform should complete the Azure estimate calculator, then submit it to finance for approval.",
        status: statusLabelFor(request.status),
        details: requestDetails(request),
        actionLabel: "Complete estimate",
        actionUrl
      })
    });
  }

  async sendPlatformHandoff(request: AzureInfraRequest): Promise<void> {
    const actionUrl = appUrl(`/requests/${request.id}`);
    await this.send({
      to: config.PLATFORM_TEAM_EMAIL,
      subject: `Approved Azure request: ${request.projectName}`,
      html: renderEmail({
        eyebrow: "Platform handoff",
        title: "Finance approved this Azure request",
        intro: "Finance approved the estimate. Platform can continue with delivery planning and implementation updates.",
        status: statusLabelFor(request.status),
        details: [...compactRequestDetails(request), { label: "Monthly estimate", value: monthlyEstimateText(request) }],
        actionLabel: "Open request",
        actionUrl
      })
    });
  }

  async sendRequesterFinanceDecision(request: AzureInfraRequest): Promise<void> {
    const requesterEmail = requesterEmailFor(request);
    if (!requesterEmail) {
      console.log("Requester finance decision email not sent because no requester email is stored", { requestId: request.id });
      return;
    }

    const decision = request.financeDecision?.decision ?? "approved";
    const approved = decision === "approved";
    const actionUrl = appUrl(`/requester/requests/${request.id}`);
    await this.send({
      to: requesterEmail,
      subject: `${approved ? "Approved" : "Rejected"}: ${request.projectName}`,
      html: renderEmail({
        eyebrow: "Finance decision",
        title: approved ? "Your Azure request was approved" : "Your Azure request was not approved",
        intro: approved
          ? "Finance approved the estimate. The platform team has been notified for the next delivery step."
          : "Finance rejected the estimate. Open the request to review the decision and any comments.",
        status: statusLabelFor(request.status),
        details: [...compactRequestDetails(request), { label: "Monthly estimate", value: monthlyEstimateText(request) }],
        actionLabel: "View decision",
        actionUrl,
        note: request.financeDecision?.comment ? `Finance comment: ${request.financeDecision.comment}` : undefined
      })
    });
  }

  async sendRequesterDeliveryComplete(request: AzureInfraRequest): Promise<void> {
    const requesterEmail = requesterEmailFor(request);
    if (!requesterEmail) {
      console.log("Requester delivery email not sent because no requester email is stored", { requestId: request.id });
      return;
    }

    const actionUrl = appUrl(`/requester/requests/${request.id}`);
    await this.send({
      to: requesterEmail,
      subject: `Delivered: ${request.projectName}`,
      html: renderEmail({
        eyebrow: "Delivery complete",
        title: "Your Azure request was delivered",
        intro: "Platform marked the request as delivered. Open the request for the delivery record and any final notes.",
        status: statusLabelFor(request.status),
        details: compactRequestDetails(request),
        actionLabel: "View delivery",
        actionUrl,
        note: request.platformDelivery?.notes ? `Platform notes: ${request.platformDelivery.notes}` : undefined
      })
    });
  }

  private async send(message: MailMessage): Promise<void> {
    await this.sendWithGraph(this.requireGraphConfig(), message);
  }

  private async sendWithGraph(graphConfig: GraphMailConfig, message: MailMessage): Promise<void> {
    const token = await this.getGraphAccessToken(graphConfig);
    const recipients = parseRecipients(message.to).map((address) => ({ emailAddress: { address } }));
    if (recipients.length === 0) {
      console.log("Graph email not sent because there are no recipients", { subject: message.subject });
      return;
    }

    const response = await fetchWithRetry(`${graphConfig.endpoint}/v1.0/users/${encodeURIComponent(graphConfig.senderUserId)}/sendMail`, {
      method: "POST",
      headers: {
        authorization: `Bearer ${token}`,
        "content-type": "application/json"
      },
      body: JSON.stringify({
        message: {
          subject: message.subject,
          body: { contentType: "HTML", content: message.html },
          toRecipients: recipients
        },
        saveToSentItems: true
      })
    });

    if (!response.ok) {
      throw new Error(`Microsoft Graph sendMail failed: ${response.status} ${await response.text()}`);
    }
  }

  private async getGraphAccessToken(graphConfig: GraphMailConfig): Promise<string> {
    if (this.graphToken && this.graphToken.expiresAt > Date.now() + 60_000) {
      return this.graphToken.accessToken;
    }

    const tokenUrl = `https://login.microsoftonline.com/${graphConfig.tenantId}/oauth2/v2.0/token`;
    const response = await fetchWithRetry(tokenUrl, {
      method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        client_id: graphConfig.clientId,
        client_secret: graphConfig.clientSecret,
        grant_type: "client_credentials",
        scope: `${graphConfig.endpoint}/.default`
      })
    });

    const payload = (await response.json()) as { access_token?: string; expires_in?: number; error_description?: string };
    if (!response.ok || !payload.access_token) {
      throw new Error(`Microsoft Graph token request failed: ${response.status} ${payload.error_description ?? "No access token returned"}`);
    }

    this.graphToken = {
      accessToken: payload.access_token,
      expiresAt: Date.now() + Math.max((payload.expires_in ?? 3600) - 120, 60) * 1000
    };
    return this.graphToken.accessToken;
  }

  private requireGraphConfig(): GraphMailConfig {
    if (!this.graphConfig) {
      throw new Error("Microsoft Graph mail is not configured. Set GRAPH_MAIL_CLIENT_SECRET and GRAPH_MAIL_SENDER_USER_ID to send real email.");
    }

    return this.graphConfig;
  }
}

function renderEmail(template: EmailTemplate): string {
  const safeActionUrl = escapeHtml(template.actionUrl);
  const details = template.details
    .filter((detail) => detail.value.trim().length > 0)
    .map(
      (detail) => `
        <tr>
          <td style="padding: 10px 0; color: #5f6b7a; font-size: 13px; line-height: 18px; width: 38%; border-bottom: 1px solid #e8edf3;">${escapeHtml(detail.label)}</td>
          <td style="padding: 10px 0; color: #172033; font-size: 14px; line-height: 20px; font-weight: 600; border-bottom: 1px solid #e8edf3;">${escapeHtml(detail.value)}</td>
        </tr>`
    )
    .join("");

  return `<!doctype html>
<html lang="en">
  <head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <meta name="x-apple-disable-message-reformatting">
    <title>${escapeHtml(template.title)}</title>
  </head>
  <body style="margin: 0; padding: 0; background: #f4f7fb; color: #172033; font-family: Arial, Helvetica, sans-serif;">
    <div style="display: none; max-height: 0; overflow: hidden; opacity: 0; color: transparent;">${escapeHtml(template.intro)}</div>
    <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background: #f4f7fb; border-collapse: collapse;">
      <tr>
        <td align="center" style="padding: 32px 16px;">
          <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width: 680px; background: #ffffff; border-collapse: collapse; border: 1px solid #dce3ee;">
            <tr>
              <td style="padding: 28px 32px 22px; border-bottom: 1px solid #e6ebf2;">
                <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border-collapse: collapse;">
                  <tr>
                    <td style="vertical-align: middle; color: #172033; font-size: 20px; line-height: 28px; font-weight: 700;">
                      Azure Infrastructure Request Portal
                    </td>
                  </tr>
                </table>
              </td>
            </tr>
            <tr>
              <td style="padding: 34px 32px 18px;">
                <div style="color: #2563eb; font-size: 12px; font-weight: 700; letter-spacing: 0.08em; text-transform: uppercase;">${escapeHtml(template.eyebrow)}</div>
                <h1 style="margin: 12px 0 14px; color: #101828; font-size: 32px; line-height: 40px; font-weight: 800;">${escapeHtml(template.title)}</h1>
                <p style="margin: 0; color: #344054; font-size: 16px; line-height: 24px;">${escapeHtml(template.intro)}</p>
                ${template.status ? `<p style="margin: 22px 0 0; color: #1d4ed8; font-size: 14px; line-height: 20px; font-weight: 700;">Status: ${escapeHtml(template.status)}</p>` : ""}
              </td>
            </tr>
            <tr>
              <td style="padding: 10px 32px 4px;">
                <table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border-collapse: collapse;">
                  ${details}
                </table>
              </td>
            </tr>
            ${template.note ? `<tr><td style="padding: 18px 32px 0;"><div style="padding: 14px 16px; background: #fff7ed; border: 1px solid #fed7aa; color: #7c2d12; font-size: 14px; line-height: 20px;">${escapeHtml(template.note)}</div></td></tr>` : ""}
            <tr>
              <td style="padding: 28px 32px 12px;">
                <a href="${safeActionUrl}" style="display: inline-block; background: #2563eb; color: #ffffff; text-decoration: none; padding: 13px 22px; border-radius: 6px; font-size: 15px; font-weight: 700;">${escapeHtml(template.actionLabel)}</a>
              </td>
            </tr>
            <tr>
              <td style="padding: 0 32px 32px;">
                <p style="margin: 0 0 8px; color: #667085; font-size: 13px; line-height: 18px;">If the button does not open, copy this link:</p>
                <div style="word-break: break-all; padding: 12px 14px; background: #f8fafc; border: 1px solid #d9e2ec; color: #1f2937; font-size: 13px; line-height: 19px;">${safeActionUrl}</div>
              </td>
            </tr>
          </table>
        </td>
      </tr>
    </table>
  </body>
</html>`;
}

function appUrl(path: string, fragment?: string): string {
  const url = new URL(config.APP_BASE_URL);
  url.pathname = `${url.pathname.replace(/\/$/, "")}/${path.replace(/^\//, "")}`;
  if (fragment) {
    url.hash = fragment;
  }
  return url.toString();
}

function requestDetails(request: AzureInfraRequest): EmailDetail[] {
  return [
    { label: "Project", value: request.projectName },
    { label: "Owner", value: request.projectOwner },
    { label: "Requester", value: displayRequester(request) },
    { label: "Department", value: request.department },
    { label: "Cost centre", value: request.costCentreCode }
  ];
}

function compactRequestDetails(request: AzureInfraRequest): EmailDetail[] {
  return [
    { label: "Project", value: request.projectName },
    { label: "Owner", value: request.projectOwner },
    { label: "Department", value: request.department },
    { label: "Cost centre", value: request.costCentreCode }
  ];
}

function statusUpdateDetails(request: AzureInfraRequest): EmailDetail[] {
  return [...compactRequestDetails(request), ...deliveryDetails(request)];
}

function deliveryDetails(request: AzureInfraRequest): EmailDetail[] {
  const delivery = request.platformDelivery;
  if (!delivery) {
    return [];
  }

  return [
    delivery.deliveryEstimate ? { label: "Delivery estimate", value: delivery.deliveryEstimate } : undefined,
    delivery.expectedDeliveryDate ? { label: "Expected delivery date", value: delivery.expectedDeliveryDate } : undefined
  ].filter((detail): detail is EmailDetail => Boolean(detail));
}

function monthlyEstimateText(request: AzureInfraRequest): string {
  return `${request.estimate.currency} ${request.estimate.monthlyTotal.toFixed(2)}`;
}

function escapeHtml(value: string): string {
  return value.replace(/[&<>"]/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[char] ?? char);
}

async function fetchWithRetry(url: string, init: RequestInit, attempts = 3): Promise<Response> {
  let lastError: unknown;
  for (let attempt = 1; attempt <= attempts; attempt += 1) {
    try {
      const response = await fetch(url, init);
      if (response.status < 500 && response.status !== 429) {
        return response;
      }
      if (attempt === attempts) {
        return response;
      }
    } catch (error) {
      lastError = error;
      if (attempt === attempts) {
        throw error;
      }
    }
    await delay(250 * 2 ** (attempt - 1));
  }
  throw lastError instanceof Error ? lastError : new Error("Request failed");
}

function delay(milliseconds: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, milliseconds));
}

function parseRecipients(value: string): string[] {
  return value
    .split(/[;,]/)
    .map((address) => address.trim())
    .filter(Boolean);
}

function requesterEmailFor(request: AzureInfraRequest): string {
  return request.requesterEmail ?? answerText(request.answers.requester_email) ?? answerText(request.answers.project_owner_email) ?? "";
}

function statusLabelFor(status: AzureInfraRequest["status"]): string {
  return {
    estimate_choice: "Waiting for requester estimate choice",
    estimate_help_required: "Platform estimate help requested",
    estimate_required: "Waiting for requester estimate",
    pending_finance: "Waiting for Finance approval",
    finance_approved: "Finance approved",
    finance_rejected: "Finance rejected",
    platform_delivery_estimate: "Waiting for platform delivery estimate",
    waiting_cyber_approval: "Waiting for cyber approval",
    firewall_request: "Firewall request in progress",
    ado_setup: "Azure DevOps setup in progress",
    monitoring_setup: "Monitoring setup in progress",
    withdrawn: "Withdrawn",
    delivered: "Delivered"
  }[status];
}

function displayRequester(request: AzureInfraRequest): string {
  const email = requesterEmailFor(request);
  if (request.requesterName && email) {
    return `${request.requesterName} <${email}>`;
  }
  return request.requesterName || email || "Unknown";
}

function answerText(value: unknown): string | undefined {
  return typeof value === "string" && value.trim().length > 0 ? value.trim() : undefined;
}
