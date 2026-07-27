import { estimateServiceCatalog } from "./estimator.js";
import type { AuthenticatedUser, AuthRole } from "./auth.js";
import type { AzureInfraRequest, EstimateLine, EstimateSnapshot } from "./types.js";

const INDICATIVE_NZD_PER_USD = 1.68;
type PortalRole = "admin" | "requester" | "platform" | "finance";

type SignInPageOptions = {
  clientId: string;
  tenantId: string;
  redirectUri: string;
  returnTo: string;
  autoComplete?: boolean;
  error?: string;
};

export function renderSignInPage(options: SignInPageOptions, cspNonce: string): string {
  const authConfig = scriptJson({
    clientId: options.clientId,
    authority: `https://login.microsoftonline.com/${options.tenantId}`,
    redirectUri: options.redirectUri,
    returnTo: options.returnTo || "/"
  });

  return page(
    "Azure Infrastructure Request Portal Sign In",
    `<section class="signin-shell">
       <div class="signin-panel">
         <p class="eyebrow">Single sign-on</p>
         <h1>Azure Infrastructure Request Portal</h1>
         <p class="lede">Sign in with Microsoft Entra ID. Your app role assignment opens the requester, platform, or finance workspace.</p>
         ${options.error ? `<div class="validation-summary"><strong>Sign-in issue</strong><p>${escapeHtml(options.error)}</p></div>` : ""}
         <div class="signin-actions">
           <button type="button" id="entra-signin">Sign in with Microsoft</button>
           <p id="signin-status" class="dynamic-note" aria-live="polite">${options.autoComplete ? "Completing sign-in..." : "Use your AUT account."}</p>
         </div>
       </div>
     </section>
    <script nonce="${escapeHtml(cspNonce)}" src="/assets/msal-browser.min.js"></script>
    <script nonce="${escapeHtml(cspNonce)}">
       (() => {
         const auth = ${authConfig};
         const status = document.getElementById('signin-status');
         const button = document.getElementById('entra-signin');
         if (!globalThis.msal) {
           status.textContent = 'Microsoft sign-in could not load. Refresh the page or contact the platform team.';
           button.disabled = true;
           return;
         }
         button.disabled = true;
         const client = new msal.PublicClientApplication({
           auth: {
             clientId: auth.clientId,
             authority: auth.authority,
             redirectUri: auth.redirectUri,
             navigateToLoginRequestUrl: false
           },
           cache: { cacheLocation: 'sessionStorage' }
         });
         const signInRequest = { scopes: ['openid', 'profile', 'email'], state: auth.returnTo };

         async function createPortalSession(response, retryWithFreshToken) {
           if (!response || !response.idToken) return false;
           status.textContent = 'Validating portal access...';
           const result = await fetch('/auth/session', {
             method: 'POST',
             headers: { 'Content-Type': 'application/json' },
             credentials: 'same-origin',
             body: JSON.stringify({ idToken: response.idToken })
           });
           if (!result.ok) {
             const payload = await result.json().catch(() => ({}));
             if (result.status === 401 && retryWithFreshToken && response.account) {
               try {
                 status.textContent = 'Refreshing Microsoft sign-in...';
                 const refreshed = await client.acquireTokenSilent({ ...signInRequest, account: response.account, forceRefresh: true });
                 return createPortalSession(refreshed, false);
               } catch (refreshError) {
                 console.warn('Microsoft sign-in token refresh failed', refreshError);
               }
             }
             status.textContent = payload.error || 'Sign-in completed, but portal access was denied.';
             return true;
           }
           const target = response.state && response.state.startsWith('/') ? response.state : auth.returnTo;
           window.location.assign(target && target.startsWith('/') ? target : '/');
           return true;
         }

         button.addEventListener('click', async () => {
           try {
             status.textContent = 'Opening Microsoft sign-in...';
             button.disabled = true;
             await client.loginRedirect(signInRequest);
           } catch (error) {
             status.textContent = error && error.message ? error.message : 'Microsoft sign-in could not be started.';
             button.disabled = false;
           }
         });

         async function restoreCachedSession() {
           const account = client.getAllAccounts()[0];
           if (!account) return false;
           status.textContent = 'Restoring portal session...';
           const response = await client.acquireTokenSilent({ ...signInRequest, account });
           return createPortalSession(response, true);
         }

         async function startSignIn() {
           try {
             await client.initialize();
             const completed = await client.handleRedirectPromise().then((response) => createPortalSession(response, true));
             if (!completed && !(await restoreCachedSession())) status.textContent = 'Use your AUT account.';
             button.disabled = false;
           } catch (error) {
             status.textContent = error && error.message ? error.message : 'Sign-in could not be started.';
             button.disabled = false;
           }
         }

         startSignIn();
       })();
    </script>`,
    cspNonce
  );
}

export function renderSsoHome(user: AuthenticatedUser, cspNonce: string): string {
  return page(
    "Azure Infrastructure Request Portal",
    `<header class="hero signin-home">
       <div>
         <p class="eyebrow">Signed in as ${escapeHtml(user.username)}</p>
         <h1>Choose your workspace</h1>
         <p class="lede">Your Microsoft Entra app roles decide which portal sections are available.</p>
       </div>
       <nav class="actions" aria-label="Account actions">
         <a class="button ghost" href="/logout">Sign out</a>
       </nav>
     </header>
     <section class="role-card-grid" aria-label="Available workspaces">
       ${renderRoleCard(user.roles, "requester", "Requester", "Submit requests, choose the estimate path, and track progress.", "/requester")}
       ${renderRoleCard(user.roles, "platform", "Platform team", "Complete estimate-help requests and deliver approved work.", "/platform")}
       ${renderRoleCard(user.roles, "finance", "Finance team", "Review estimated spend and record finance decisions.", "/finance")}
     </section>
     <section class="panel compact-panel">
      <h2>Access roles</h2>
       <dl>
         <dt>Signed-in user</dt><dd>${escapeHtml(user.name)} (${escapeHtml(user.username)})</dd>
         <dt>Portal roles</dt><dd>${user.roles.map(formatRoleName).join(", ")}</dd>
       </dl>
     </section>`,
    cspNonce
  );
}

function renderRoleCard(roles: AuthRole[], role: AuthRole, title: string, copy: string, href: string): string {
  const enabled = roles.includes(role);
  return `<article class="role-card ${enabled ? "" : "is-disabled"}">
    <span class="queue-status">${enabled ? "Available" : "Role required"}</span>
    <h2>${escapeHtml(title)}</h2>
    <p>${escapeHtml(copy)}</p>
    ${enabled ? `<a class="button" href="${escapeHtml(href)}">Open ${escapeHtml(title)}</a>` : `<span class="button ghost" aria-disabled="true">No access</span>`}
  </article>`;
}

function formatRoleName(role: AuthRole): string {
  return role === "platform" ? "Platform team" : role === "finance" ? "Finance team" : "Requester";
}

export function renderPortalHome(requests: AzureInfraRequest[], csrfToken: string, cspNonce: string): string {
  const estimateRequiredCount = requests.filter((request) => ["estimate_choice", "estimate_help_required", "estimate_required"].includes(request.status)).length;
  const pendingCount = requests.filter((request) => request.status === "pending_finance").length;
  const deliveryCount = requests.filter((request) => ["platform_delivery_estimate", "waiting_cyber_approval", "firewall_request", "ado_setup", "monitoring_setup"].includes(request.status)).length;
  const deliveredCount = requests.filter((request) => request.status === "delivered" || request.status === "finance_approved").length;
  const rejectedCount = requests.filter((request) => request.status === "finance_rejected").length;
  const latestRows = renderRequestRows(requests.slice(0, 10));

  return page(
    "Azure Infrastructure Request Portal",
    `<header class="hero">
       <div>
         <p class="eyebrow">Local workflow</p>
         <h1>Azure Infrastructure Request Portal</h1>
         <p class="lede">Submit requests, complete cost estimates, route finance approvals, and track platform handoff from one place.</p>
       </div>
       <nav class="actions" aria-label="Portal shortcuts">
         <a class="button" href="/requester#request-form" data-top-shortcut>New request</a>
         <a class="button secondary" href="#request-queue">Request queue</a>
         <a class="button ghost" href="/requester">Requester view</a>
         <a class="button ghost" href="/platform">Platform view</a>
         <a class="button ghost" href="/finance">Finance view</a>
       </nav>
     </header>

     <section class="metrics" aria-label="Request status summary">
       <article><span>${requests.length}</span><p>Total requests</p></article>
       <article><span>${estimateRequiredCount}</span><p>Estimate queue</p></article>
       <article><span>${pendingCount}</span><p>Pending finance</p></article>
       <article><span>${deliveryCount}</span><p>Platform delivery</p></article>
       <article><span>${deliveredCount}</span><p>Delivered</p></article>
       <article><span>${rejectedCount}</span><p>Rejected</p></article>
     </section>

     <section id="request-form" class="panel">
       <div class="panel-heading">
         <div>
           <p class="eyebrow">Requester</p>
           <h2>New Azure Request</h2>
         </div>
       </div>
      ${renderNativeRequestForm(csrfToken, cspNonce)}
     </section>

     <section id="request-queue" class="panel">
       <div class="panel-heading">
         <div>
           <p class="eyebrow">Workflow</p>
           <h2>Request Queue</h2>
         </div>
         <a href="/requests">Full queue</a>
       </div>
       <table>
         <thead><tr><th>Project</th><th>Owner</th><th>Status</th><th>Next action</th><th>Monthly estimate</th><th>Created</th></tr></thead>
         <tbody>${latestRows || "<tr><td colspan='6'>No requests yet.</td></tr>"}</tbody>
       </table>
    </section>`,
      cspNonce
  );
}

  export function renderRequesterView(requests: AzureInfraRequest[], csrfToken: string, cspNonce: string): string {
  const openRequests = requests.filter((request) => !["delivered", "finance_rejected", "withdrawn"].includes(request.status));
  const waitingForRequester = requests.filter((request) => ["estimate_choice", "estimate_required"].includes(request.status));
  const waitingForOthers = openRequests.length - waitingForRequester.length;

  return page(
    "Requester View",
    `<p class="breadcrumb"><a href="/workspaces">Workspaces</a><span>/</span><strong>Requester</strong></p>
     <header class="hero role-hero role-hero--requester">
       <div>
         <p class="eyebrow">Requester view</p>
         <h1>Submit and track requests</h1>
         <p class="lede">Create a request, choose the estimate path, and follow finance and platform progress from one place.</p>
       </div>
       <nav class="actions" aria-label="Role shortcuts">
         <a class="button" href="#request-form">New request</a>
         <a class="button secondary" href="#requester-queue">My request status</a>
       </nav>
     </header>

     <section class="metrics role-metrics" aria-label="Requester summary">
       <article><span>${requests.length}</span><p>Total submitted</p></article>
       <article><span>${openRequests.length}</span><p>In progress</p></article>
       <article><span>${waitingForRequester.length}</span><p>Need requester action</p></article>
       <article><span>${waitingForOthers}</span><p>With platform or finance</p></article>
     </section>

     <section id="request-form" class="panel">
       <div class="panel-heading"><div><p class="eyebrow">Requester</p><h2>New Azure Request</h2></div></div>
      ${renderNativeRequestForm(csrfToken, cspNonce)}
     </section>

    ${renderRoleQueuePanel("requester-queue", "Requester", "My Request Status", requests, "No submitted requests yet.", "requester")}`,
      cspNonce
  );
}

  export function renderPlatformView(requests: AzureInfraRequest[], cspNonce: string): string {
  const estimateRequests = requests.filter((request) => request.status === "estimate_help_required");
  const deliveryRequests = requests.filter((request) => ["platform_delivery_estimate", "finance_approved", "waiting_cyber_approval", "firewall_request", "ado_setup", "monitoring_setup"].includes(request.status));
  const platformRequests = [...estimateRequests, ...deliveryRequests];
  const deliveredRequests = requests.filter((request) => request.status === "delivered");

  return page(
    "Platform Team View",
    `<p class="breadcrumb"><a href="/workspaces">Workspaces</a><span>/</span><strong>Platform team</strong></p>
     <header class="hero role-hero role-hero--platform">
       <div>
         <p class="eyebrow">Platform team view</p>
         <h1>Estimate and deliver Azure work</h1>
         <p class="lede">Complete estimate-help requests, add delivery dates after finance approval, then progress cyber, firewall, ADO, monitoring, and delivery.</p>
       </div>
       <nav class="actions" aria-label="Role shortcuts">
         <a class="button" href="#platform-estimates">Estimate help</a>
         <a class="button secondary" href="#platform-delivery">Delivery work</a>
       </nav>
     </header>

     <section class="metrics role-metrics" aria-label="Platform summary">
       <article><span>${platformRequests.length}</span><p>Platform queue</p></article>
       <article><span>${estimateRequests.length}</span><p>Estimate help</p></article>
       <article><span>${deliveryRequests.length}</span><p>Delivery stages</p></article>
       <article><span>${deliveredRequests.length}</span><p>Delivered</p></article>
     </section>

    ${renderRoleQueuePanel("platform-estimates", "Platform team", "Estimate Help Queue", estimateRequests, "No estimate-help requests are waiting for platform.", "platform")}
    ${renderRoleQueuePanel("platform-delivery", "Platform team", "Delivery Queue", deliveryRequests, "No finance-approved delivery work is waiting for platform.", "platform")}`,
      cspNonce
  );
}

  export function renderFinanceView(requests: AzureInfraRequest[], cspNonce: string): string {
  const pendingRequests = requests.filter((request) => request.status === "pending_finance");
  const approvedRequests = requests.filter((request) => ["finance_approved", "platform_delivery_estimate", "waiting_cyber_approval", "firewall_request", "ado_setup", "monitoring_setup", "delivered"].includes(request.status));
  const rejectedRequests = requests.filter((request) => request.status === "finance_rejected");

  return page(
    "Finance Team View",
    `<p class="breadcrumb"><a href="/workspaces">Workspaces</a><span>/</span><strong>Finance team</strong></p>
     <header class="hero role-hero role-hero--finance">
       <div>
         <p class="eyebrow">Finance team view</p>
         <h1>Review estimated spend</h1>
         <p class="lede">Finance only receives requests after a requester or platform team has submitted the cost estimate.</p>
       </div>
       <nav class="actions" aria-label="Role shortcuts">
         <a class="button" href="#finance-approval">Approval queue</a>
         <a class="button secondary" href="#finance-history">Decision history</a>
       </nav>
     </header>

     <section class="metrics role-metrics" aria-label="Finance summary">
       <article><span>${pendingRequests.length}</span><p>Awaiting finance</p></article>
       <article><span>${approvedRequests.length}</span><p>Approved or in delivery</p></article>
       <article><span>${rejectedRequests.length}</span><p>Rejected</p></article>
       <article><span>${estimateTotalNzdForRequests(pendingRequests).toFixed(2)}</span><p>Pending NZD monthly</p></article>
     </section>

     ${renderRoleQueuePanel("finance-approval", "Finance team", "Approval Queue", pendingRequests, "No requests are waiting for finance approval.", "finance")}
     ${renderRoleQueuePanel("finance-history", "Finance team", "Decision History", [...approvedRequests, ...rejectedRequests], "No finance decisions have been recorded yet.", "finance")}`,
    cspNonce
  );
}

function renderRoleQueuePanel(id: string, eyebrow: string, title: string, requests: AzureInfraRequest[], emptyText: string, role: PortalRole): string {
  const rows = renderRoleRequestRows(requests, role);
  return `<section id="${escapeHtml(id)}" class="panel role-panel">
    <div class="panel-heading">
      <div><p class="eyebrow">${escapeHtml(eyebrow)}</p><h2>${escapeHtml(title)}</h2></div>
    </div>
    <table>
      <thead><tr><th>Project</th><th>Owner</th><th>Status</th><th>Next action</th><th>Monthly estimate</th><th>Created</th></tr></thead>
      <tbody>${rows || `<tr><td colspan='6'>${escapeHtml(emptyText)}</td></tr>`}</tbody>
    </table>
  </section>`;
}

function estimateTotalNzdForRequests(requests: AzureInfraRequest[]): number {
  return requests.reduce((total, request) => total + estimateTotalNzd(request.estimate), 0);
}

export function renderRequestList(requests: AzureInfraRequest[], cspNonce: string): string {
  const rows = renderRequestRows(requests);

  return page(
    "Azure Requests",
    `<p><a href="/workspaces">Back to workspaces</a></p>
     <h1>Azure Requests</h1>
     <table>
       <thead><tr><th>Project</th><th>Owner</th><th>Status</th><th>Next action</th><th>Monthly estimate</th><th>Created</th></tr></thead>
       <tbody>${rows || "<tr><td colspan='6'>No requests yet.</td></tr>"}</tbody>
    </table>`,
      cspNonce
  );
}

  export function renderRequest(request: AzureInfraRequest, role: PortalRole, csrfToken: string, cspNonce: string): string {
  const estimateSubmitted = isEstimateSubmitted(request);
  const hasSavedEstimate = request.estimate.lines.length > 0 && (estimateSubmitted || hasCalculatorImportEstimate(request));
  const hasOnlyCalculatorImportLines = hasSavedEstimate && request.estimate.lines.every((line) => line.source === "azure-pricing-calculator");
  const estimateBreakdownHead = hasOnlyCalculatorImportLines
    ? "<tr><th>Service</th><th>Calculator name</th><th>Region</th><th>Qty</th><th>Price basis</th><th>Monthly</th><th>Source</th></tr>"
    : "<tr><th>Service</th><th>SKU</th><th>Region</th><th>Qty</th><th>Unit price</th><th>Monthly</th><th>Source</th></tr>";
  const totalCards = estimateSubmitted ? renderEstimateTotalCards(request.estimate) : "";
  const lines = request.estimate.lines.map(renderEstimateLineRow).join("");
  const answers = renderAnswerTables(request.answers);
  const estimateForm = renderCostEstimateForm(request, role, csrfToken, cspNonce);
  const estimateGuidance = renderEstimateGuidance(request);
  const nextStepPanel = renderRoleNextStepPanel(request, role, totalCards, estimateGuidance, estimateForm, csrfToken);
  const decisionPanel = renderFinanceDecisionPanel(request, role, csrfToken);
  const submissionManagementPanel = renderSubmissionManagementPanel(request, role, csrfToken, cspNonce);
  const savedEstimateTotals = hasSavedEstimate ? renderSavedEstimateTotalTable(request.estimate) : "";
  const estimateBreakdown = hasSavedEstimate
    ? `<section class="panel compact-panel">
       <h2>Estimate Breakdown</h2>
       <table class="cost-breakdown-table"><thead>${estimateBreakdownHead}</thead><tbody>${lines || "<tr><td colspan='7'>No Azure resources selected.</td></tr>"}</tbody></table>
       <h3>Assumptions</h3>
       <ul class="assumption-list">${request.estimate.assumptions.map((item) => `<li>${escapeHtml(item)}</li>`).join("")}</ul>
     </section>`
    : "";
  const breadcrumb = role === "admin"
    ? `<p class="breadcrumb"><a href="/workspaces">Back to workspaces</a><span>/</span><a href="/requests">All requests</a></p>`
    : `<p class="breadcrumb"><a href="/${role}">Back to ${escapeHtml(role)} view</a><span>/</span><strong>Request detail</strong></p>`;

  return page(
    request.projectName,
    `${breadcrumb}
     <section class="request-hero">
       <div>
         <p class="eyebrow">Request detail</p>
         <h1>${escapeHtml(request.projectName)}</h1>
       </div>
       <span class="status-pill">${escapeHtml(formatStatus(request.status))}</span>
     </section>
     ${renderWorkflowStepper(request)}
     <section class="summary">
       <article><span>Owner</span><strong>${escapeHtml(request.projectOwner)}</strong></article>
       <article><span>Department</span><strong>${escapeHtml(request.department)}</strong></article>
       <article><span>Cost Centre</span><strong>${escapeHtml(request.costCentreCode)}</strong></article>
       <article><span>Monthly Estimate</span><strong>${hasSavedEstimate ? `${request.estimate.currency} ${request.estimate.monthlyTotal.toFixed(2)}` : "Not submitted"}</strong>${hasSavedEstimate ? `<small>${estimateSubmitted ? `NZD ${estimateTotalNzd(request.estimate).toFixed(2)}` : "Saved estimate. Submit for finance review"}</small>` : `<small>Complete the estimate step first</small>`}</article>
     </section>
     ${submissionManagementPanel}
     ${nextStepPanel}
     ${decisionPanel}
     ${estimateBreakdown}
     <h2>Submitted Answers</h2>
     ${savedEstimateTotals}
     ${answers}`,
    cspNonce
  );
}

function isEstimateSubmitted(request: AzureInfraRequest): boolean {
  return !["estimate_choice", "estimate_required", "estimate_help_required"].includes(request.status);
}

function hasCalculatorImportEstimate(request: AzureInfraRequest): boolean {
  return answerArray(request.answers.azure_calculator_import_file).length > 0 || request.estimate.lines.some((line) => line.source === "azure-pricing-calculator");
}

function renderEstimateLineRow(line: EstimateLine): string {
  const monthlyNzd = line.currency === "USD" ? line.monthlyCost * INDICATIVE_NZD_PER_USD : line.monthlyCost;
  if (line.source === "azure-pricing-calculator") {
    return `
        <tr>
          <td>${escapeHtml(line.service)}</td>
          <td>${escapeHtml(line.sku)}${line.skuName ? `<small>${escapeHtml(line.skuName)}</small>` : ""}</td>
          <td>${escapeHtml(line.region)}</td>
          <td><strong>${line.quantity}</strong><small>${escapeHtml(line.unit)}</small></td>
          <td><span class="table-kicker">Price basis</span><strong>Monthly total</strong><small>Azure Calculator export</small></td>
          <td><strong>${line.currency} ${line.monthlyCost.toFixed(2)}</strong><small class="money-alt">NZD ${monthlyNzd.toFixed(2)}</small></td>
          <td>${renderEstimateLineSource(line)}</td>
        </tr>`;
  }

  return `
        <tr>
          <td>${escapeHtml(line.service)}</td>
          <td>${escapeHtml(line.sku)}${line.skuName ? `<small>${escapeHtml(line.skuName)}</small>` : ""}</td>
          <td>${escapeHtml(line.region)}</td>
          <td>${line.quantity}<small>${escapeHtml(line.unit)}</small></td>
          <td>${line.currency} ${line.unitPrice.toFixed(4)}<small>${escapeHtml(line.unitOfMeasure ?? line.unit)}</small></td>
          <td><strong>${line.currency} ${line.monthlyCost.toFixed(2)}</strong><small class="money-alt">NZD ${monthlyNzd.toFixed(2)}</small></td>
          <td>${renderEstimateLineSource(line)}</td>
        </tr>`;
}

function renderEstimateLineSource(line: EstimateLine): string {
  const sourceLabel = line.source === "azure-retail-prices" ? "Azure Retail Prices" : line.source === "azure-pricing-calculator" ? "Azure Pricing Calculator" : "Fallback assumption";
  const metadata = [
    line.meterName ? `Meter: ${line.meterName}` : "",
    line.productName ? `Product: ${line.productName}` : "",
    line.armSkuName ? `ARM SKU: ${line.armSkuName}` : "",
    line.isPrimaryMeterRegion ? "Primary meter" : ""
  ].filter(Boolean);

  return `${escapeHtml(sourceLabel)}${metadata.length > 0 ? `<small>${escapeHtml(metadata.join(" | "))}</small>` : ""}`;
}

type EstimateServiceCatalogItem = (typeof estimateServiceCatalog)[number];

type EstimateServiceRow = {
  service: EstimateServiceCatalogItem;
  selectedSku?: string;
  selectedCount?: string;
  selectedUsage?: string;
};

function renderNextStepPanel(request: AzureInfraRequest, totalCards: string, estimateGuidance: string, estimateForm: string, csrfToken: string): string {
  if (request.status === "estimate_choice") {
    return `<section class="next-step" id="estimate">
      <div class="panel-heading"><div><p class="eyebrow">Next step</p><h2>Cost Estimate Choice</h2></div></div>
      <div class="choice-actions">
        <article>
          <strong>Need help with cost estimate</strong>
          <p>Route this to the platform team to complete the calculator with the requester.</p>
          <form method="post" action="/requests/${request.id}/estimate-choice">${renderCsrfInput(csrfToken)}<input type="hidden" name="choice" value="help" /><button type="submit">I need help</button></form>
        </article>
        <article>
          <strong>Submit estimate myself</strong>
          <p>Open the Azure estimate calculator now and submit products, SKUs, counts, and usage.</p>
          <form method="post" action="/requests/${request.id}/estimate-choice">${renderCsrfInput(csrfToken)}<input type="hidden" name="choice" value="self" /><button type="submit">Submit myself</button></form>
        </article>
      </div>
    </section>`;
  }

  if (request.status === "estimate_required" || request.status === "estimate_help_required") {
    const isPlatformEstimate = request.status === "estimate_help_required";
    const eyebrow = isPlatformEstimate ? "Platform team" : "Next step";
    const title = isPlatformEstimate ? "Platform Cost Estimate" : "Cost Estimate";
    const helpText = isPlatformEstimate ? "Requester needs help; platform completes the Azure calculator and submits it to finance." : "Review the recommended Azure products, adjust SKU, count, and usage, then submit the estimate for finance approval.";
    return `<section class="next-step" id="estimate">
      <div class="panel-heading"><div><p class="eyebrow">${escapeHtml(eyebrow)}</p><h2>${escapeHtml(title)}</h2></div></div>
      ${isPlatformEstimate ? `<div class="waiting-panel"><span class="queue-status queue-status--estimate_help_required">Platform estimate required</span><p>Requester selected Need help. This request stays with platform until the estimate is submitted, then it moves to finance.</p></div>` : ""}
      ${estimateGuidance}
      <div class="estimate-workbench">
        <aside class="estimate-sidebar">${totalCards}<div class="estimate-note"><strong>Pricing note</strong><p>Monthly totals exclude tax, reservations, support, and enterprise discounts.</p></div></aside>
        <div><p class="workbench-copy">${escapeHtml(helpText)}</p>${estimateForm}</div>
      </div>
    </section>`;
  }

  if (request.status === "pending_finance") {
    return `<section class="next-step" id="estimate">
      <div class="panel-heading"><div><p class="eyebrow">Next step</p><h2>Waiting for Finance Approval</h2></div></div>
      <div class="waiting-panel"><strong>Estimate submitted.</strong><p>Finance can now review the monthly cost and approve or reject the request below.</p>${totalCards}</div>
    </section>`;
  }

  return renderPlatformStagePanel(request, "admin", csrfToken);
}

function renderRoleNextStepPanel(request: AzureInfraRequest, role: PortalRole, totalCards: string, estimateGuidance: string, estimateForm: string, csrfToken: string): string {
  if (role === "admin") {
    return renderNextStepPanel(request, totalCards, estimateGuidance, estimateForm, csrfToken);
  }

  if (role === "requester") {
    if (request.status === "withdrawn") {
      return renderStatusPanel("Requester", "Withdrawn", "This request was withdrawn and is closed.", totalCards);
    }
    if (request.status === "estimate_choice" || request.status === "estimate_required") {
      return renderNextStepPanel(request, totalCards, estimateGuidance, estimateForm, csrfToken);
    }
    if (request.status === "estimate_help_required") {
      return renderStatusPanel("Requester", "Waiting for Platform Estimate", "The request is with the platform team because help was selected for cost estimation.", totalCards);
    }
    if (request.status === "pending_finance") {
      return renderStatusPanel("Requester", "Waiting for Finance Approval", "The estimate has been submitted and finance is reviewing the monthly spend.", totalCards);
    }
    if (["platform_delivery_estimate", "finance_approved", "waiting_cyber_approval", "firewall_request", "ado_setup", "monitoring_setup"].includes(request.status)) {
      return renderStatusPanel("Requester", "With Platform Delivery", "Finance has approved this request. Platform delivery, cyber, firewall, ADO, or monitoring work is in progress.", totalCards);
    }
    return renderPlatformStagePanel(request, role, csrfToken);
  }

  if (role === "platform") {
    if (request.status === "withdrawn") {
      return renderStatusPanel("Platform team", "Withdrawn", "This request was withdrawn and is closed.", totalCards);
    }
    if (request.status === "estimate_help_required") {
      return renderNextStepPanel(request, totalCards, estimateGuidance, estimateForm, csrfToken);
    }
    if (["platform_delivery_estimate", "finance_approved", "waiting_cyber_approval", "firewall_request", "ado_setup", "monitoring_setup", "delivered", "finance_rejected"].includes(request.status)) {
      return renderPlatformStagePanel(request, role, csrfToken);
    }
    if (request.status === "pending_finance") {
      return renderStatusPanel("Platform team", "Waiting for Finance", "The cost estimate is complete. Platform delivery starts after finance approval.", totalCards);
    }
    return renderStatusPanel("Platform team", "Waiting for Requester", "No platform action is required until the requester chooses an estimate path or submits the estimate.", totalCards);
  }

  if (request.status === "pending_finance") {
    return renderStatusPanel("Finance team", "Ready for Finance Review", "Review the estimate and submit the finance decision in the finance section below.", totalCards);
  }
  if (request.status === "withdrawn") {
    return renderStatusPanel("Finance team", "Withdrawn", "This request was withdrawn and is closed.", totalCards);
  }
  if (["estimate_choice", "estimate_help_required", "estimate_required"].includes(request.status)) {
    return renderStatusPanel("Finance team", "Waiting for Estimate", "Finance will receive this request after the requester or platform team submits a cost estimate.", totalCards);
  }
  if (request.status === "finance_rejected") {
    return renderStatusPanel("Finance team", "Finance Rejected", "This request was rejected by finance and is closed.", totalCards);
  }
  return renderStatusPanel("Finance team", "Finance Approved", "Finance approval is complete. Platform delivery owns the remaining workflow.", totalCards);
}

function renderStatusPanel(eyebrow: string, title: string, copy: string, totalCards: string): string {
  return `<section class="next-step">
    <div class="panel-heading"><div><p class="eyebrow">${escapeHtml(eyebrow)}</p><h2>${escapeHtml(title)}</h2></div></div>
    <div class="waiting-panel"><p>${escapeHtml(copy)}</p>${totalCards}</div>
  </section>`;
}

function renderFinanceDecisionPanel(request: AzureInfraRequest, role: PortalRole, csrfToken: string): string {
  if (role !== "admin" && role !== "finance") {
    return "";
  }

  const body = ["estimate_choice", "estimate_help_required", "estimate_required"].includes(request.status)
    ? `<div class="approval-hold">
         <strong>Estimate required before finance approval.</strong>
         <p>This request appears for finance approval only after the estimate is submitted.</p>
       </div>`
    : request.status === "pending_finance"
      ? `<form class="finance-decision-form" method="post" action="/requests/${request.id}/finance-decision">
        ${renderCsrfInput(csrfToken)}
        ${renderReturnRoleInput(role)}
        <div class="finance-decision-grid">
          <label class="finance-comment-field"><span>Finance comment</span><textarea name="comment" placeholder="Add approval notes, budget conditions, or rejection reason"></textarea></label>
          <label><span>Decided by</span><input name="decidedBy" placeholder="name or email" /></label>
        </div>
        <div class="finance-action-row">
          <p>Record the finance outcome for this estimate.</p>
          <div>
            <button type="submit" class="approve-action" name="decision" value="approved">Approve</button>
            <button type="submit" class="reject-action" name="decision" value="rejected">Reject</button>
          </div>
        </div>
       </form>`
      : `<div class="finance-decision-summary"><span>Decision recorded</span><strong>${escapeHtml(request.financeDecision?.decision ?? request.status)}</strong></div>`;

  return `<section class="panel compact-panel finance-decision-panel">
    <div class="panel-heading"><div><p class="eyebrow">Finance team</p><h2>Finance Decision</h2></div></div>
    ${body}
  </section>`;
}

function renderPlatformStagePanel(request: AzureInfraRequest, role: PortalRole, csrfToken: string): string {
  const delivery = request.platformDelivery;
  if (request.status === "platform_delivery_estimate" || request.status === "finance_approved") {
    return `<section class="next-step" id="platform-delivery">
      <div class="panel-heading"><div><p class="eyebrow">Platform team</p><h2>Platform Delivery Estimate</h2></div></div>
      <form method="post" action="/requests/${request.id}/platform-update">
        ${renderCsrfInput(csrfToken)}
        ${renderReturnRoleInput(role)}
        <input type="hidden" name="stage" value="delivery-estimate" />
        <label>Delivery estimate <textarea name="deliveryEstimate" placeholder="Summarize delivery work, dependencies, and expected effort">${escapeHtml(delivery?.deliveryEstimate ?? "")}</textarea></label>
        <label>Expected delivery date <input type="date" name="expectedDeliveryDate" value="${escapeHtml(delivery?.expectedDeliveryDate ?? "")}" required /></label>
        <label>Updated by <input name="updatedBy" placeholder="name or email" value="${escapeHtml(delivery?.updatedBy ?? "")}" /></label>
        <button type="submit">Save delivery estimate</button>
      </form>
    </section>`;
  }

  if (request.status === "waiting_cyber_approval") {
    return renderPlatformActionForm(request, role, "Cyber approval", "waiting_cyber_approval", "cyber-approval", "Mark cyber approval complete", `Expected delivery date: ${delivery?.expectedDeliveryDate || "Not set"}`, csrfToken);
  }
  if (request.status === "firewall_request") {
    return renderPlatformActionForm(request, role, "Firewall request", "firewall_request", "firewall-request", "Mark firewall request complete", "Firewall/private access work is required before delivery can continue.", csrfToken);
  }
  if (request.status === "ado_setup") {
    return renderPlatformActionForm(request, role, "ADO setup", "ado_setup", "ado-setup", "Mark ADO setup complete", "Code deployment was selected, so Azure DevOps setup is part of delivery.", csrfToken);
  }
  if (request.status === "monitoring_setup") {
    return renderPlatformActionForm(request, role, "Monitoring setup", "monitoring_setup", "monitoring-setup", "Mark delivered", "Monitoring must be configured before this request is delivered.", csrfToken);
  }
  if (request.status === "delivered") {
    return `<section class="next-step"><div class="panel-heading"><div><p class="eyebrow">Complete</p><h2>Delivered</h2></div></div><div class="waiting-panel"><strong>Request delivered.</strong><p>Expected delivery date: ${escapeHtml(delivery?.expectedDeliveryDate ?? "Not set")}</p><p>Delivered at: ${escapeHtml(delivery?.deliveredAt ?? request.updatedAt)}</p></div></section>`;
  }
  if (request.status === "finance_rejected") {
    return `<section class="next-step"><div class="panel-heading"><div><p class="eyebrow">Closed</p><h2>Finance Rejected</h2></div></div><div class="waiting-panel"><strong>This request is closed.</strong><p>Finance rejected the estimated spend.</p></div></section>`;
  }
  if (request.status === "withdrawn") {
    return `<section class="next-step"><div class="panel-heading"><div><p class="eyebrow">Closed</p><h2>Withdrawn</h2></div></div><div class="waiting-panel"><strong>This request is withdrawn.</strong><p>The submission is closed and kept for history.</p></div></section>`;
  }
  return "";
}

function renderPlatformActionForm(request: AzureInfraRequest, role: PortalRole, title: string, statusClass: string, stage: string, buttonText: string, copy: string, csrfToken: string): string {
  return `<section class="next-step" id="platform-delivery">
    <div class="panel-heading"><div><p class="eyebrow">Platform team</p><h2>${escapeHtml(title)}</h2></div></div>
    <div class="waiting-panel"><span class="queue-status queue-status--${escapeHtml(statusClass)}">${escapeHtml(formatStatus(request.status))}</span><p>${escapeHtml(copy)}</p></div>
    <form method="post" action="/requests/${request.id}/platform-update">
      ${renderCsrfInput(csrfToken)}
      ${renderReturnRoleInput(role)}
      <input type="hidden" name="stage" value="${escapeHtml(stage)}" />
      <label>Notes <textarea name="notes" placeholder="Add completion notes or ticket reference">${escapeHtml(request.platformDelivery?.notes ?? "")}</textarea></label>
      <label>Updated by <input name="updatedBy" placeholder="name or email" value="${escapeHtml(request.platformDelivery?.updatedBy ?? "")}" /></label>
      <button type="submit">${escapeHtml(buttonText)}</button>
    </form>
  </section>`;
}

function renderReturnRoleInput(role: PortalRole): string {
  return role === "requester" || role === "platform" || role === "finance" ? `<input type="hidden" name="returnRole" value="${escapeHtml(role)}" />` : "";
}

function renderCsrfInput(csrfToken: string): string {
  return `<input type="hidden" name="_csrf" value="${escapeHtml(csrfToken)}" />`;
}

function renderSubmissionManagementPanel(request: AzureInfraRequest, role: PortalRole, csrfToken: string, cspNonce: string): string {
  if (role !== "requester" && role !== "platform") {
    return "";
  }

  const isWithdrawn = request.status === "withdrawn";
  const requesterLocked = role === "requester" && !["estimate_choice", "estimate_required", "estimate_help_required", "pending_finance", "finance_rejected"].includes(request.status);
  const canWithdraw = !isWithdrawn && request.status !== "delivered";
  if (isWithdrawn) {
    return `<section id="submission-management" class="panel compact-panel submission-management-panel">
      <div class="panel-heading"><div><p class="eyebrow">Submission management</p><h2>Withdrawn</h2></div></div>
      <div class="waiting-panel"><strong>This request is withdrawn.</strong><p>The submission is closed and kept for history.</p></div>
    </section>`;
  }
  if (requesterLocked) {
    return `<section id="submission-management" class="panel compact-panel submission-management-panel">
      <div class="panel-heading"><div><p class="eyebrow">Submission management</p><h2>Edit, Withdraw or Delete</h2></div></div>
      <div class="waiting-panel"><strong>This request is locked for requester edits.</strong><p>Platform owns changes after finance approval or delivery has started.</p></div>
    </section>`;
  }

  const managementTitle = role === "platform" ? "Platform Edit, Withdraw or Delete" : "Edit, Withdraw or Delete";
  const editLabel = role === "platform" ? "Edit submission as platform" : "Edit submission";

  const editForm = renderNativeRequestForm(csrfToken, cspNonce, {
    action: `/requests/${request.id}/submission`,
    submitLabel: "Save submission changes",
    initialAnswers: request.answers,
    returnRole: role,
    intro: "Update the submitted answers, then save the request.",
    formClass: "ms-form submission-edit-form"
  });

  return `<section id="submission-management" class="panel compact-panel submission-management-panel">
    <div class="panel-heading"><div><p class="eyebrow">Submission management</p><h2>${escapeHtml(managementTitle)}</h2></div></div>
    <div class="submission-management-grid">
      <details class="submission-edit-disclosure" open>
        <summary>${escapeHtml(editLabel)}</summary>
        ${editForm}
      </details>
      ${canWithdraw ? `<form class="submission-withdraw-form submission-delete-compact" method="post" action="/requests/${request.id}/withdraw">
        ${renderCsrfInput(csrfToken)}
        ${renderReturnRoleInput(role)}
        <input type="hidden" name="withdrawConfirm" value="withdraw" />
        <button type="submit" class="warning-action">Withdraw request</button>
      </form>` : ""}
      <form class="submission-delete-form submission-delete-compact" method="post" action="/requests/${request.id}/delete">
        ${renderCsrfInput(csrfToken)}
        ${renderReturnRoleInput(role)}
        <input type="hidden" name="deleteConfirm" value="delete" />
        <button type="submit" class="danger-action">Delete submission</button>
      </form>
    </div>
  </section>`;
}

function renderCostEstimateForm(request: AzureInfraRequest, role: PortalRole, csrfToken: string, cspNonce: string): string {
  return `${renderOfficialAzureCalculatorPanel(request, role, csrfToken)}${renderImportedEstimateSubmitForm(request, role, csrfToken)}${renderOfficialCalculatorScript(cspNonce)}`;
}

function renderImportedEstimateSubmitForm(request: AzureInfraRequest, role: PortalRole, csrfToken: string): string {
  if (!hasCalculatorImportEstimate(request) || !["estimate_required", "estimate_help_required"].includes(request.status)) {
    return "";
  }

  return `<form class="estimate-submit-form" method="post" action="/requests/${request.id}/estimate-submit">
    ${renderCsrfInput(csrfToken)}
    ${renderReturnRoleInput(role)}
    <button type="submit">Submit imported estimate to finance</button>
  </form>`;
}

function renderOfficialAzureCalculatorPanel(request: AzureInfraRequest, role: PortalRole, csrfToken: string): string {
  const importedCalculatorLines = request.estimate.lines.filter((line) => line.source === "azure-pricing-calculator");
  const rows = importedCalculatorLines.length > 0 ? [] : selectedEstimateServiceRows(request);
  const region = answerText(request.answers.azure_region) || request.estimate.region;
  const importedHandoffLines = importedCalculatorLines.map((line, index) => ({
    service: line.service,
    sku: line.sku,
    count: "Imported row",
    usage: "Calculator export",
    usageUnit: "",
    monthly: `${line.currency} ${line.monthlyCost.toFixed(2)}`,
    text: `${index + 1}. ${line.service} | Region: ${line.region} | SKU: ${line.sku} | Monthly total: ${line.currency} ${line.monthlyCost.toFixed(2)}`
  }));
  const portalHandoffLines = rows.map((row, index) => {
    const service = row.service.label;
    const sku = row.selectedSku || row.service.defaultSku;
    const count = row.selectedCount || "1";
    const usage = row.selectedUsage || estimateUsageText(row.service, request.answers);
    const usageUnit = row.service.usage.unit;
    const estimateLine = request.estimate.lines.find((line) => normalizeCatalogText(line.service) === normalizeCatalogText(service) && normalizeCatalogText(line.sku) === normalizeCatalogText(sku));
    const monthly = estimateLine ? `${estimateLine.currency} ${estimateLine.monthlyCost.toFixed(2)}` : "Save estimate to calculate";
    return {
      service,
      sku,
      count,
      usage,
      usageUnit,
      monthly,
      text: `${index + 1}. ${service} | Region: ${region} | SKU: ${sku} | Count: ${count} | Usage: ${usage} ${usageUnit} | Current estimate: ${monthly}`
    };
  });
  const handoffLines = importedHandoffLines.length > 0 ? importedHandoffLines : portalHandoffLines;
  const copyText = [
    `Azure Pricing Calculator handoff`,
    `Project: ${request.projectName}`,
    `Region: ${region}`,
    `Official calculator: https://azure.microsoft.com/en-us/pricing/calculator/?msockid=195108e78504679118211ff6842e660e`,
    "",
    ...handoffLines.map((line) => line.text)
  ].join("\n");
  const tableHead = importedCalculatorLines.length > 0
    ? "<tr><th>Service</th><th>Calculator name</th><th>Region</th><th>Parsed from</th><th>Monthly</th></tr>"
    : "<tr><th>Service</th><th>SKU</th><th>Count</th><th>Usage</th><th>Saved monthly</th></tr>";
  const tableRows = importedCalculatorLines.length > 0
    ? importedCalculatorLines
      .map((line) => `<tr><th scope="row">${escapeHtml(line.service)}</th><td>${escapeHtml(line.sku)}</td><td>${escapeHtml(line.region)}</td><td>Azure Calculator export</td><td><strong>${line.currency} ${line.monthlyCost.toFixed(2)}</strong></td></tr>`)
      .join("")
    : handoffLines
      .map((line) => `<tr><th scope="row">${escapeHtml(line.service)}</th><td>${escapeHtml(line.sku)}</td><td>${escapeHtml(line.count)}</td><td>${escapeHtml(line.usage)} ${escapeHtml(line.usageUnit)}</td><td>${escapeHtml(line.monthly)}</td></tr>`)
      .join("");

  return `<section class="official-calculator-panel" aria-label="Official Azure Pricing Calculator">
    <div class="official-calculator-header">
      <div>
        <span>Microsoft Azure Pricing Calculator</span>
        <strong>Validate in the official calculator</strong>
      </div>
      <div class="official-calculator-actions">
        <a class="button" href="https://azure.microsoft.com/en-us/pricing/calculator/?msockid=195108e78504679118211ff6842e660e" target="_blank" rel="noopener">Open Azure calculator</a>
        <button type="button" class="secondary-action" data-copy-official-estimate>Copy estimate lines</button>
      </div>
    </div>
    <ol class="calculator-instructions" aria-label="Azure Calculator import steps">
      <li><strong>Open Azure calculator</strong><span>Add the services and export the estimate as CSV or XLSX.</span></li>
      <li><strong>Upload the export here</strong><span>The portal parses service, calculator name, region, and monthly cost.</span></li>
      <li><strong>Review and submit</strong><span>Check the parsed rows, then send the imported estimate to finance.</span></li>
    </ol>
    <textarea class="official-calculator-copy" readonly data-official-estimate-copy>${escapeHtml(copyText)}</textarea>
    <form class="calculator-import-form" method="post" action="/requests/${request.id}/estimate-import" enctype="multipart/form-data">
      ${renderCsrfInput(csrfToken)}
      ${renderReturnRoleInput(role)}
      <label>Upload Azure calculator export
        <input type="file" name="estimateFile" accept=".csv,.xlsx,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" required />
      </label>
      <button type="submit">Import estimate</button>
    </form>
    <div class="calculator-table-wrapper">
      <table class="official-calculator-table">
        <thead>${tableHead}</thead>
        <tbody>${tableRows || "<tr><td colspan='5'>Add services above to prepare the official calculator handoff.</td></tr>"}</tbody>
      </table>
    </div>
  </section>`;
}

function renderOfficialCalculatorScript(cspNonce: string): string {
  return `<script nonce="${escapeHtml(cspNonce)}">
    (() => {
      const showCopied = (button) => {
        const original = button.textContent;
        button.textContent = 'Copied estimate lines';
        setTimeout(() => { button.textContent = original; }, 1600);
      };
      document.querySelectorAll('[data-copy-official-estimate]').forEach((button) => {
        button.addEventListener('click', async () => {
          const panel = button.closest('.official-calculator-panel');
          const textArea = panel?.querySelector('[data-official-estimate-copy]');
          if (!textArea) return;
          try {
            await navigator.clipboard.writeText(textArea.value);
            showCopied(button);
          } catch (error) {
            textArea.select();
            document.execCommand('copy');
            showCopied(button);
          }
        });
      });
    })();
  </script>`;
}

function renderEstimateServiceRow(row: EstimateServiceRow, answers: Record<string, unknown>): string {
  const { service } = row;

  if (service.key === "virtual_machine") {
    return renderVmPickerRow(row, answers);
  }

  const selectedSku =
    row.selectedSku ||
    answerText(answers[`service_${service.key}_sku`]) ||
    (service.label === "Azure SQL Database" ? answerText(answers.database_sku) : "") ||
    answerText(answers.compute_sku_or_plan) ||
    service.defaultSku;
  const selectedCount = row.selectedCount || answerText(answers[`service_${service.key}_count`]) || answerText(answers.resource_quantity_per_environment) || "1";
  const selectedUsage = row.selectedUsage || estimateUsageText(service, answers);
  return `<tr data-service-key="${escapeHtml(service.key)}">
    <th scope="row">${escapeHtml(service.label)}<input type="hidden" name="service_${escapeHtml(service.key)}_include" value="Yes" /></th>
    <td class="sku-cell">
      <select name="service_${escapeHtml(service.key)}_sku" data-dynamic-sku data-service-key="${escapeHtml(service.key)}" aria-label="${escapeHtml(service.label)} SKU">
        ${renderSelectOptions(service.skuOptions, selectedSku)}
      </select>
      <span class="sku-price-badge" data-sku-price></span>
    </td>
    <td>${renderNumberStepper(`service_${service.key}_count`, boundedNumberText(selectedCount, "1", 1, 10), 1, 10, "count")}</td>
    <td><span class="usage-label">${escapeHtml(service.usage.label)}</span>${renderNumberStepper(`service_${service.key}_usage`, selectedUsage, service.usage.min, service.usage.max, service.usage.unit)}</td>
    <td><button type="button" class="ghost-action" data-remove-service>Remove</button></td>
  </tr>`;
}

function renderVmPickerRow(row: EstimateServiceRow, answers: Record<string, unknown>): string {
  const service = row.service;
  const selectedSku = row.selectedSku || answerText(answers.service_virtual_machine_sku) || "";
  const selectedOs = String(answerText(answers.service_virtual_machine_os) || "linux").toLowerCase();
  const selectedCount = row.selectedCount || answerText(answers.service_virtual_machine_count) || "1";
  const selectedUsage = row.selectedUsage || estimateUsageText(service, answers);
  return `<tr data-service-key="virtual_machine" data-vm-row>
    <th scope="row">Virtual Machine<input type="hidden" name="service_virtual_machine_include" value="Yes" /></th>
    <td class="vm-picker-cell">
      <div class="vm-picker-filters">
        <label>OS<select name="service_virtual_machine_os" data-vm-os>
          <option value="linux"${selectedOs !== "windows" ? " selected" : ""}>Linux</option>
          <option value="windows"${selectedOs === "windows" ? " selected" : ""}>Windows</option>
        </select></label>
        <label>Tier<select data-vm-tier>
          <option value="">All</option>
          <option value="Standard">Standard</option>
          <option value="Basic">Basic</option>
        </select></label>
        <label>Category<select data-vm-category>
          <option value="">All categories</option>
          <option>General purpose</option>
          <option>Compute optimized</option>
          <option>Memory optimized</option>
          <option>GPU</option>
          <option>High performance compute</option>
          <option>Storage optimized</option>
        </select></label>
        <label>Series<select data-vm-series><option value="">All series</option></select></label>
      </div>
      <div class="vm-instance-row">
        <select name="service_virtual_machine_sku" data-vm-instance aria-label="Virtual Machine instance">
          <option value="${escapeHtml(selectedSku)}">${escapeHtml(selectedSku || "Loading\u2026")}</option>
        </select>
        <span class="sku-price-badge" data-vm-price></span>
      </div>
    </td>
    <td>${renderNumberStepper("service_virtual_machine_count", boundedNumberText(selectedCount, "1", 1, 10), 1, 10, "count")}</td>
    <td><span class="usage-label">${escapeHtml(service.usage.label)}</span>${renderNumberStepper("service_virtual_machine_usage", selectedUsage, service.usage.min, service.usage.max, service.usage.unit)}</td>
    <td><button type="button" class="ghost-action" data-remove-service>Remove</button></td>
  </tr>`;
}

function selectedEstimateServiceRows(request: AzureInfraRequest): EstimateServiceRow[] {
  const answers = request.answers;
  const rows: EstimateServiceRow[] = [];

  for (const service of estimateServiceCatalog) {
    const includeKey = `service_${service.key}_include`;
    const skuKey = `service_${service.key}_sku`;
    const countKey = `service_${service.key}_count`;
    const usageKey = `service_${service.key}_usage`;
    const rowCount = Math.max(answerArray(answers[includeKey]).length, answerArray(answers[skuKey]).length, answerArray(answers[countKey]).length, answerArray(answers[usageKey]).length);
    for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
      if (answerValueAt(answers[includeKey], rowIndex) === "Yes") {
        rows.push({
          service,
          selectedSku: answerValueAt(answers[skuKey], rowIndex) || service.defaultSku,
          selectedCount: answerValueAt(answers[countKey], rowIndex) || "1",
          selectedUsage: answerValueAt(answers[usageKey], rowIndex) || estimateUsageText(service, answers)
        });
      }
    }
  }

  if (rows.length > 0) {
    return rows;
  }

  for (const label of answerArray(answers.azure_resource_services)) {
    const service = estimateServiceCatalog.find((item) => normalizeCatalogText(item.label) === normalizeCatalogText(label));
    if (service) {
      rows.push({ service });
    }
  }

  if (rows.length > 0) {
    return rows;
  }

  return request.estimate.lines.flatMap((line) => {
    const service = estimateServiceCatalog.find((item) => normalizeCatalogText(item.label) === normalizeCatalogText(line.service));
    return service ? [{ service, selectedSku: line.sku }] : [];
  });
}

function renderEstimateGuidance(request: AzureInfraRequest): string {
  const answers = request.answers;
  const selectedCount = selectedEstimateServiceRows(request).length;
  const fallbackCount = request.estimate.lines.filter((line) => line.source === "fallback-assumption").length;
  const calculatorImportCount = request.estimate.lines.filter((line) => line.source === "azure-pricing-calculator").length;
  const readiness = selectedCount === 0 ? "Needs products" : fallbackCount > 0 ? "Needs price review" : "Ready for finance review";
  const readinessDetail =
    selectedCount === 0
      ? "Add at least one product to produce a finance estimate."
      : fallbackCount > 0
        ? `${fallbackCount} line${fallbackCount === 1 ? "" : "s"} used fallback pricing and should be checked.`
        : calculatorImportCount === request.estimate.lines.length
          ? "All current lines were imported from the Azure Pricing Calculator export."
          : calculatorImportCount > 0
            ? `${calculatorImportCount} line${calculatorImportCount === 1 ? "" : "s"} came from the Azure Pricing Calculator export; the rest matched Azure Retail Prices API data.`
        : "All current lines matched Azure Retail Prices API data.";
  const guidanceItems = [
    ["Environment scope", answerText(answers.environments) || "Prod", `${estimateEnvironmentMultiplier(answers)}x multiplier`],
    ["Criticality", answerText(answers.application_criticality) || "Not captured", answerText(answers.disaster_recovery_required) === "Yes" ? "DR required" : "No DR selected"],
    ["Network", answerText(answers.network_access) || "Not captured", answerText(answers.require_domain) === "Yes" ? "Domain required" : "No domain selected"],
    ["Monitoring", answerText(answers.platform_monitoring_required) || "Not captured", answerArray(answers.integration).join(", ") || "No integration detail"]
  ];

  return `<section class="estimate-guidance" aria-label="Estimate planning context">
    <div class="estimate-readiness">
      <span>Estimate status</span>
      <strong>${escapeHtml(readiness)}</strong>
      <p>${escapeHtml(readinessDetail)}</p>
    </div>
    <div class="guidance-grid">
      ${guidanceItems
        .map(([label, value, detail]) => `<article><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}</strong><small>${escapeHtml(detail)}</small></article>`)
        .join("")}
    </div>
  </section>`;
}

type EstimateRecommendation = {
  key: string;
  label: string;
  reason: string;
};

function estimateRecommendations(request: AzureInfraRequest): EstimateRecommendation[] {
  const answers = request.answers;
  const recommendations: EstimateRecommendation[] = [];
  const add = (key: string, reason: string) => {
    const service = estimateServiceCatalog.find((item) => item.key === key);
    if (!service || recommendations.some((item) => item.key === key)) {
      return;
    }
    recommendations.push({ key: service.key, label: service.label, reason });
  };

  if (answerText(answers.require_azure_resource) === "Yes") {
    add("app_service", "Baseline application hosting for a new Azure workload.");
    add("storage_account", "Common storage for files, diagnostics, or application data.");
  }
  if (answerText(answers.platform_monitoring_required) === "Yes") {
    add("application_insights_log_analytics", "Monitoring was requested, so include logs and telemetry.");
  }
  if (answerText(answers.service_principal_app_registration) === "Yes") {
    add("key_vault", "App registrations often need secret or certificate storage.");
  }
  if (answerText(answers.disaster_recovery_required) === "Yes") {
    add("storage_account", "DR usually changes storage redundancy and backup assumptions.");
  }
  if (answerText(answers.require_domain) === "Yes") {
    add("application_gateway", "Domain and ingress requirements may need an application gateway or WAF.");
  }
  const integrationText = answerArray(answers.integration).join(" ").toLowerCase();
  if (answerText(answers.network_access) === "Private" || integrationText.includes("on-prem")) {
    add("vpn_gateway", "Private or on-premises integration may need network gateway capacity.");
  }
  if (answerText(answers.code_deployment) === "Yes") {
    add("container_registry", "Deployment workflows commonly need an artifact or image registry.");
  }

  return recommendations;
}

function renderEstimateRecommendations(recommendations: EstimateRecommendation[]): string {
  if (recommendations.length === 0) {
    return "";
  }
  return `<div class="estimate-recommendations" aria-label="Recommended products">
    <span>Recommended from request</span>
    ${recommendations
      .map(
        (recommendation) => `<button type="button" class="recommendation-card" data-add-service-key="${escapeHtml(recommendation.key)}"><strong>${escapeHtml(recommendation.label)}</strong><small>${escapeHtml(recommendation.reason)}</small></button>`
      )
      .join("")}
  </div>`;
}

function estimateUsageText(service: (typeof estimateServiceCatalog)[number], answers: Record<string, unknown>): string {
  const explicitValue = answerText(answers[`service_${service.key}_usage`]);
  const legacyValue = service.usage.legacyKey ? answerText(answers[service.usage.legacyKey]) : "";
  return boundedNumberText(explicitValue || legacyValue, String(service.usage.defaultValue), service.usage.min, service.usage.max);
}

function renderEstimateTotalCards(estimate: EstimateSnapshot): string {
  return `<div class="estimate-totals" aria-label="Estimate totals">
    <article><span>Total monthly</span><strong>${escapeHtml(estimate.currency)} ${estimate.monthlyTotal.toFixed(2)}</strong></article>
    <article><span>Total monthly in NZD</span><strong>NZD ${estimateTotalNzd(estimate).toFixed(2)}</strong><small>Indicative rate: 1 USD = ${INDICATIVE_NZD_PER_USD.toFixed(2)} NZD</small></article>
  </div>`;
}

function renderSavedEstimateTotalTable(estimate: EstimateSnapshot): string {
  const monthlyNzd = estimateTotalNzd(estimate);
  return `<section class="answer-section">
    <h3>Saved Estimate Total</h3>
    <table class="answer-table">
      <thead><tr><th>Period</th><th>Total</th><th>Indicative NZD</th></tr></thead>
      <tbody>
        <tr><th scope="row">Monthly</th><td>${escapeHtml(estimate.currency)} ${estimate.monthlyTotal.toFixed(2)}</td><td>NZD ${monthlyNzd.toFixed(2)}</td></tr>
        <tr><th scope="row">Yearly</th><td>${escapeHtml(estimate.currency)} ${(estimate.monthlyTotal * 12).toFixed(2)}</td><td>NZD ${(monthlyNzd * 12).toFixed(2)}</td></tr>
      </tbody>
    </table>
  </section>`;
}

function estimateTotalNzd(estimate: EstimateSnapshot): number {
  return estimate.currency === "USD" ? estimate.monthlyTotal * INDICATIVE_NZD_PER_USD : estimate.monthlyTotal;
}

function renderNumberStepper(name: string, value: string, min: number, max: number, unit: string): string {
  return `<div class="number-stepper" data-number-stepper>
    <button type="button" class="stepper-button" data-stepper-delta="-1" aria-label="Decrease ${escapeHtml(name)}">-</button>
    <input type="number" name="${escapeHtml(name)}" value="${escapeHtml(value)}" min="${min}" max="${max}" step="1" />
    <button type="button" class="stepper-button" data-stepper-delta="1" aria-label="Increase ${escapeHtml(name)}">+</button>
    <span>${escapeHtml(unit)}</span>
  </div>`;
}

function boundedNumberText(value: unknown, fallback: string, min: number, max: number): string {
  const parsed = Number(answerText(value) || fallback);
  if (!Number.isFinite(parsed)) {
    return fallback;
  }
  return String(Math.min(max, Math.max(min, Math.trunc(parsed))));
}

function renderEstimateCalculatorScript(cspNonce: string): string {
  return `<script nonce="${escapeHtml(cspNonce)}">
    (() => {
      const form = document.currentScript.previousElementSibling;
      if (!form?.matches('.estimate-form')) return;
      const catalog = ${JSON.stringify(estimateServiceCatalog)};
      const picker = form.querySelector('[data-service-picker]');
      const addButton = form.querySelector('[data-add-service]');
      const body = form.querySelector('[data-estimate-services]');
      const copyOfficialButton = form.querySelector('[data-copy-official-estimate]');
      const skuCache = new Map();
      const vmCache = new Map();
      const escapeHtml = (v) => String(v).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'})[c]||c);
      const optionHtml = (options, selected) => options.map(o => '<option value="' + escapeHtml(o) + '"' + (o===selected?' selected':'') + '>' + escapeHtml(o) + '</option>').join('');
      const stepperHtml = (name, value, min, max, unit) => '<div class="number-stepper" data-number-stepper>' +
        '<button type="button" class="stepper-button" data-stepper-delta="-1" aria-label="Decrease ' + escapeHtml(name) + '">-</button>' +
        '<input type="number" name="' + escapeHtml(name) + '" value="' + escapeHtml(value) + '" min="' + min + '" max="' + max + '" step="1" />' +
        '<button type="button" class="stepper-button" data-stepper-delta="1" aria-label="Increase ' + escapeHtml(name) + '">+</button>' +
        '<span>' + escapeHtml(unit) + '</span></div>';
      const getRegion = () => form.querySelector('select[name="azure_region"]')?.value || 'australiaeast';

      function buildOfficialCalculatorCopy() {
        const lines = ['Azure Pricing Calculator handoff', 'Region: ' + getRegion(), 'Official calculator: https://azure.microsoft.com/en-us/pricing/calculator/?msockid=195108e78504679118211ff6842e660e', ''];
        for (const row of body.querySelectorAll('[data-service-key]')) {
          const service = row.querySelector('th')?.childNodes?.[0]?.textContent?.trim() || row.dataset.serviceKey;
          const skuSelect = row.querySelector('select[name$="_sku"]');
          const sku = skuSelect?.value || '';
          const count = row.querySelector('input[name$="_count"]')?.value || '1';
          const usageInput = row.querySelector('input[name$="_usage"]');
          const usage = usageInput?.value || '';
          const usageUnit = usageInput?.closest('[data-number-stepper]')?.querySelector('span')?.textContent || '';
          lines.push((lines.length - 3) + '. ' + service + ' | SKU: ' + sku + ' | Count: ' + count + ' | Usage: ' + usage + ' ' + usageUnit);
        }
        return lines.join('\n');
      }

      copyOfficialButton?.addEventListener('click', async () => {
        const copyText = buildOfficialCalculatorCopy();
        const fallback = form.querySelector('[data-official-estimate-copy]');
        if (fallback) fallback.value = copyText;
        try {
          await navigator.clipboard.writeText(copyText);
          const original = copyOfficialButton.textContent;
          copyOfficialButton.textContent = 'Copied estimate lines';
          setTimeout(() => { copyOfficialButton.textContent = original; }, 1600);
        } catch (error) {
          fallback?.select();
        }
      });

      // ── Generic dynamic SKU loader ──
      async function loadSkusForRow(row, serviceKey, region) {
        const sel = row.querySelector('select[data-dynamic-sku]');
        if (!sel) return;
        const key = serviceKey + ':' + region;
        let opts = skuCache.get(key);
        if (!opts) {
          sel.disabled = true;
          try {
            const r = await fetch('/api/service-skus?serviceKey=' + encodeURIComponent(serviceKey) + '&region=' + encodeURIComponent(region));
            if (r.ok) { opts = await r.json(); skuCache.set(key, opts); }
          } catch(e) { console.warn('SKU load failed', serviceKey, e); }
          sel.disabled = false;
        }
        if (opts && opts.length) {
          const prev = sel.value;
          sel.innerHTML = opts.map(o => '<option value="' + escapeHtml(o.value) + '" data-up="' + o.unitPrice + '" data-unit="' + escapeHtml(o.unit) + '"' + (o.value===prev?' selected':'') + '>' + escapeHtml(o.label) + '</option>').join('');
          if (prev && !sel.value) sel.selectedIndex = 0;
        }
        updateSkuBadge(row);
      }
      function updateSkuBadge(row) {
        const sel = row.querySelector('select[data-dynamic-sku]');
        const badge = row.querySelector('[data-sku-price]');
        if (!sel || !badge) return;
        const opt = sel.options[sel.selectedIndex];
        if (opt && opt.dataset.up) {
          const up = parseFloat(opt.dataset.up), unit = opt.dataset.unit || '1 Hour';
          const priceStr = up < 0.01 ? up.toFixed(6) : up.toFixed(4);
          const unitShort = unit.replace(/^1\s*/i, '');
          const monthly = /hour/i.test(unit) ? ' \u00b7 ~$' + (up * 730).toFixed(2) + '/mo' : '';
          badge.textContent = '$' + priceStr + '/' + unitShort + monthly;
        } else { badge.textContent = ''; }
      }

      // ── VM picker ──
      async function loadVmInstances(row, region, os) {
        const instSel = row.querySelector('[data-vm-instance]');
        if (!instSel) return;
        const key = 'vm:' + region + ':' + os;
        let insts = vmCache.get(key);
        if (!insts) {
          instSel.disabled = true;
          instSel.innerHTML = '<option>Loading\u2026</option>';
          try {
            const r = await fetch('/api/vm-instances?region=' + encodeURIComponent(region) + '&os=' + encodeURIComponent(os));
            insts = r.ok ? await r.json() : [];
            vmCache.set(key, insts);
          } catch(e) { insts = []; }
          instSel.disabled = false;
        }
        row._vmInsts = insts;
        refreshVmSeries(row);
        refreshVmInstances(row);
      }
      function refreshVmSeries(row) {
        const ser = row.querySelector('[data-vm-series]');
        if (!ser) return;
        const tier = row.querySelector('[data-vm-tier]')?.value || '';
        const cat  = row.querySelector('[data-vm-category]')?.value || '';
        const all  = (row._vmInsts || []).filter(i => (!tier||i.tier===tier) && (!cat||i.category===cat));
        const set  = new Set(all.map(i=>i.series));
        const cur  = ser.value;
        ser.innerHTML = '<option value="">All series</option>';
        [...set].sort().forEach(s => { const o = document.createElement('option'); o.value=o.textContent=s; o.selected=s===cur; ser.appendChild(o); });
      }
      function refreshVmInstances(row) {
        const instSel = row.querySelector('[data-vm-instance]');
        if (!instSel) return;
        const tier = row.querySelector('[data-vm-tier]')?.value || '';
        const cat  = row.querySelector('[data-vm-category]')?.value || '';
        const ser  = row.querySelector('[data-vm-series]')?.value || '';
        const filtered = (row._vmInsts || []).filter(i => (!tier||i.tier===tier) && (!cat||i.category===cat) && (!ser||i.series===ser));
        const prev = instSel.value;
        instSel.innerHTML = '<option value="">Select instance\u2026</option>';
        filtered.forEach(i => {
          const o = document.createElement('option');
          o.value = i.armSkuName;
          const vcStr = i.vCpus ? ' \u00b7 ' + i.vCpus + ' vCPUs' : '';
          const prStr = i.unitPrice < 0.01 ? i.unitPrice.toFixed(6) : i.unitPrice.toFixed(4);
          o.textContent = i.displayName + vcStr + ' \u2014 $' + prStr + '/hr';
          o.selected = i.armSkuName === prev;
          instSel.appendChild(o);
        });
        if (!instSel.value && prev) { instSel.value = prev; }
        updateVmBadge(row);
      }
      function updateVmBadge(row) {
        const instSel = row.querySelector('[data-vm-instance]');
        const badge   = row.querySelector('[data-vm-price]');
        if (!instSel || !badge) return;
        const inst = (row._vmInsts || []).find(i => i.armSkuName === instSel.value);
        badge.textContent = inst ? '$' + inst.unitPrice.toFixed(4) + '/hr \u00b7 ~$' + (inst.unitPrice*730).toFixed(2) + '/mo' : '';
      }
      function initVmPicker(row) {
        row.querySelector('[data-vm-os]')?.addEventListener('change', () => { const region = getRegion(), os = row.querySelector('[data-vm-os]')?.value||'linux'; vmCache.delete('vm:'+region+':'+os); loadVmInstances(row, region, os); });
        row.querySelector('[data-vm-tier]')?.addEventListener('change', () => { refreshVmSeries(row); refreshVmInstances(row); });
        row.querySelector('[data-vm-category]')?.addEventListener('change', () => { refreshVmSeries(row); refreshVmInstances(row); });
        row.querySelector('[data-vm-series]')?.addEventListener('change', () => refreshVmInstances(row));
        row.querySelector('[data-vm-instance]')?.addEventListener('change', () => updateVmBadge(row));
        loadVmInstances(row, getRegion(), row.querySelector('[data-vm-os]')?.value || 'linux');
      }

      // ── Row HTML templates ──
      const serviceRowHtml = (service) =>
        '<th scope="row">' + escapeHtml(service.label) + '<input type="hidden" name="service_' + escapeHtml(service.key) + '_include" value="Yes" /></th>' +
        '<td class="sku-cell"><select name="service_' + escapeHtml(service.key) + '_sku" data-dynamic-sku data-service-key="' + escapeHtml(service.key) + '" aria-label="' + escapeHtml(service.label) + ' SKU">' + optionHtml(service.skuOptions, service.defaultSku) + '</select><span class="sku-price-badge" data-sku-price></span></td>' +
        '<td>' + stepperHtml('service_' + service.key + '_count', '1', 1, 10, 'count') + '</td>' +
        '<td><span class="usage-label">' + escapeHtml(service.usage.label) + '</span>' + stepperHtml('service_' + service.key + '_usage', String(service.usage.defaultValue), service.usage.min, service.usage.max, service.usage.unit) + '</td>' +
        '<td><button type="button" class="ghost-action" data-remove-service>Remove</button></td>';
      const vmRowHtml = (service) =>
        '<th scope="row">Virtual Machine<input type="hidden" name="service_virtual_machine_include" value="Yes" /></th>' +
        '<td class="vm-picker-cell">' +
          '<div class="vm-picker-filters">' +
            '<label>OS <select name="service_virtual_machine_os" data-vm-os><option value="linux">Linux</option><option value="windows">Windows</option></select></label>' +
            '<label>Tier <select data-vm-tier><option value="">All</option><option value="Standard">Standard</option><option value="Basic">Basic</option></select></label>' +
            '<label>Category <select data-vm-category><option value="">All</option><option>General purpose</option><option>Compute optimized</option><option>Memory optimized</option><option>GPU</option><option>High performance compute</option><option>Storage optimized</option></select></label>' +
            '<label>Series <select data-vm-series><option value="">All series</option></select></label>' +
          '</div>' +
          '<div class="vm-instance-row">' +
            '<select name="service_virtual_machine_sku" data-vm-instance aria-label="Virtual Machine instance"><option value="">Select instance\u2026</option></select>' +
            '<span class="sku-price-badge" data-vm-price></span>' +
          '</div>' +
        '</td>' +
        '<td>' + stepperHtml('service_virtual_machine_count', '1', 1, 10, 'count') + '</td>' +
        '<td><span class="usage-label">' + escapeHtml(service.usage.label) + '</span>' + stepperHtml('service_virtual_machine_usage', String(service.usage.defaultValue), service.usage.min, service.usage.max, service.usage.unit) + '</td>' +
        '<td><button type="button" class="ghost-action" data-remove-service>Remove</button></td>';

      // ── Add service ──
      const syncPicker = () => { for (const o of picker.options) o.disabled = false; };
      const syncEmpty = () => {
        if (body.children.length === 0) { body.innerHTML = '<tr data-empty-estimate><td colspan="5">Select a service above, then add it to the estimate.</td></tr>'; return; }
        body.querySelector('[data-empty-estimate]')?.remove();
      };
      const addService = (key) => {
        const service = catalog.find(s => s.key === key);
        if (!service) return;
        body.querySelector('[data-empty-estimate]')?.remove();
        const row = document.createElement('tr');
        row.dataset.serviceKey = service.key;
        if (service.key === 'virtual_machine') {
          row.dataset.vmRow = '';
          row.innerHTML = vmRowHtml(service);
          body.append(row);
          initVmPicker(row);
        } else {
          row.innerHTML = serviceRowHtml(service);
          body.append(row);
          loadSkusForRow(row, service.key, getRegion());
        }
        syncPicker();
        syncEmpty();
      };

      addButton.addEventListener('click', () => { addService(picker.value); picker.value = ''; });
      form.addEventListener('click', (event) => {
        const rec = event.target.closest('[data-add-service-key]');
        if (rec) { addService(rec.dataset.addServiceKey); rec.remove(); syncPicker(); return; }
        const btn = event.target.closest('[data-stepper-delta]');
        if (!btn) return;
        const input = btn.closest('[data-number-stepper]')?.querySelector('input[type="number"]');
        if (!input) return;
        const min=Number(input.min||0), max=Number(input.max||10), cur=Number(input.value||min);
        input.value = String(Math.min(max,Math.max(min,cur+Number(btn.dataset.stepperDelta))));
        input.dispatchEvent(new Event('input',{bubbles:true}));
      });
      body.addEventListener('click', (event) => {
        const rb = event.target.closest('[data-remove-service]');
        if (!rb) return;
        rb.closest('[data-service-key]')?.remove();
        syncPicker(); syncEmpty();
      });
      body.addEventListener('change', (event) => {
        const sel = event.target.closest('select[data-dynamic-sku]');
        if (sel) updateSkuBadge(sel.closest('[data-service-key]'));
      });

      // Region change refreshes all rows
      form.querySelector('select[name="azure_region"]')?.addEventListener('change', () => {
        const region = getRegion();
        for (const r of body.querySelectorAll('[data-service-key]:not([data-vm-row])')) {
          loadSkusForRow(r, r.dataset.serviceKey, region);
        }
        for (const r of body.querySelectorAll('[data-vm-row]')) {
          loadVmInstances(r, region, r.querySelector('[data-vm-os]')?.value||'linux');
        }
      });

      syncEmpty(); syncPicker();
      // Bootstrap already-rendered rows
      const region = getRegion();
      for (const r of body.querySelectorAll('[data-service-key]:not([data-vm-row])')) {
        loadSkusForRow(r, r.dataset.serviceKey, region);
      }
      for (const r of body.querySelectorAll('[data-vm-row]')) {
        initVmPicker(r);
      }
    })();
  </script>`;
}

function renderSelectOptions(options: string[], selectedValue: string): string {
  return options
    .map((option) => `<option value="${escapeHtml(option)}" ${option === selectedValue ? "selected" : ""}>${escapeHtml(option)}</option>`)
    .join("");
}

function scriptJson(value: unknown): string {
  return JSON.stringify(value).replace(/</g, "\\u003c");
}

function page(title: string, body: string, cspNonce: string): string {
  return `<!doctype html>
  <html lang="en">
    <head>
      <meta charset="utf-8" />
      <meta name="viewport" content="width=device-width, initial-scale=1" />
      <title>${escapeHtml(title)}</title>
      <script nonce="${escapeHtml(cspNonce)}">
        if ('scrollRestoration' in history) history.scrollRestoration = 'manual';
        if (location.hash === '#request-form') {
          history.replaceState(null, '', location.pathname + location.search);
          window.addEventListener('load', () => window.scrollTo(0, 0), { once: true });
        }
      </script>
      <style nonce="${escapeHtml(cspNonce)}">
        :root { color-scheme: light; font-family: Aptos, Segoe UI, sans-serif; color: #17202a; background: #f4f1e8; }
        html { overflow-anchor: none; scroll-behavior: smooth; }
        body { margin: 0; padding: clamp(16px, 2vw, 32px); background: linear-gradient(180deg, #edf4ee 0, #f4f1e8 320px); }
        main { width: min(100%, 1520px); margin: 0 auto; }
        h1, h2 { color: #163832; letter-spacing: 0; }
        h3 { color: #20342f; }
        .breadcrumb { align-items: center; display: flex; gap: 8px; margin: 0 0 12px; }
        .breadcrumb span { color: #7a7570; }
        .request-hero { align-items: end; background: #163832; color: white; display: flex; justify-content: space-between; gap: 20px; margin-bottom: 14px; padding: 24px; }
        .request-hero h1 { color: white; font-size: clamp(2rem, 4vw, 3.1rem); margin: 0; }
        .request-hero .eyebrow { color: #e8c15d; }
        .status-pill { background: #e8c15d; border-radius: 999px; color: #163832; font-size: 0.78rem; font-weight: 900; letter-spacing: 0.08em; padding: 8px 12px; text-transform: uppercase; white-space: nowrap; }
        .hero { display: flex; justify-content: space-between; gap: 24px; align-items: end; padding: 28px; border: 1px solid #d6cfbf; background: #fffdf7; }
        .hero h1 { margin: 0; font-size: clamp(2rem, 5vw, 3.8rem); }
        .lede { max-width: 720px; font-size: 1.08rem; color: #41564f; }
        .eyebrow { margin: 0 0 8px; color: #806017; font-size: 0.78rem; font-weight: 800; letter-spacing: 0.08em; text-transform: uppercase; }
        .actions { display: flex; flex-wrap: wrap; gap: 10px; }
        .button { display: inline-flex; align-items: center; justify-content: center; min-height: 40px; border-radius: 4px; background: #0f766e; color: #fff; padding: 0 14px; font-weight: 800; text-decoration: none; }
        .button.secondary { background: #23564d; }
        .button.ghost { background: #fffdf7; color: #0f5b54; border: 1px solid #b7c6bd; }
        .signin-shell { align-items: center; display: grid; min-height: calc(100vh - 64px); }
        .signin-panel { background: #fffdf7; border: 1px solid #d6cfbf; box-shadow: 0 24px 80px rgba(22, 56, 50, 0.12); display: grid; gap: 18px; max-width: 760px; padding: 32px; }
        .signin-panel h1 { font-size: clamp(2rem, 5vw, 3.8rem); margin: 0; }
        .signin-actions { display: grid; gap: 10px; justify-items: start; }
        .signin-home { margin-bottom: 18px; }
        .role-card-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 14px; margin: 18px 0; }
        .role-card { background: #fffdf7; border: 1px solid #d6cfbf; display: grid; gap: 10px; padding: 18px; }
        .role-card h2, .role-card p { margin: 0; }
        .role-card.is-disabled { background: #f4f1e8; color: #6b6258; }
        .role-card.is-disabled .button { pointer-events: none; }
        .metrics { display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 12px; margin: 18px 0; }
        .metrics article { background: #e7f0e8; border: 1px solid #cad8cf; padding: 16px; }
        .metrics span { display: block; font-size: 2rem; font-weight: 800; color: #163832; }
        .metrics p { margin: 4px 0 0; color: #41564f; }
        .panel { background: #fffdf7; border: 1px solid #d6cfbf; padding: 18px; margin: 18px 0; }
        #request-form, #request-queue { scroll-margin-top: 24px; }
        .panel-heading { display: flex; align-items: end; justify-content: space-between; gap: 16px; margin-bottom: 14px; }
        .panel-heading h2 { margin: 0; }
        table { width: 100%; border-collapse: collapse; background: #fffdf7; margin: 16px 0 28px; }
        th, td { text-align: left; border-bottom: 1px solid #ddd7c8; padding: 10px 12px; vertical-align: top; }
        th { background: #e7f0e8; color: #20342f; }
        a { color: #005f73; }
        form { display: grid; gap: 14px; background: #fffdf7; border: 1px solid #ddd7c8; padding: 16px; }
        fieldset { border: 1px solid #ddd7c8; display: grid; gap: 14px; margin: 0; padding: 14px; }
        legend { color: #163832; font-weight: 800; padding: 0 6px; }
        .form-grid { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 14px; }
        .choice-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 10px; }
        .full-span { grid-column: 1 / -1; }
        .ms-form { background: #fff; border-color: #d1d1d1; gap: 18px; max-width: 960px; }
        .ms-form-intro { color: #323130; margin: 0; }
        .required-note { color: #a4262c; font-size: 0.9rem; margin: 0; }
        .form-section { border: 0; border-top: 1px solid #edebe9; padding: 18px 0 0; }
        .form-section legend { color: #323130; font-size: 1.35rem; padding: 0; }
        .form-question { border-top: 1px solid #edebe9; display: grid; gap: 10px; overflow-anchor: none; padding: 18px 0; }
        .question-title { align-items: baseline; color: #323130; display: flex; flex-wrap: wrap; gap: 8px; font-size: 1rem; font-weight: 600; }
        .question-number { min-width: 1.8rem; }
        .required-mark { color: #a4262c; }
        .question-type { color: #605e5c; font-size: 0.9rem; font-weight: 400; }
        .info-icon { align-items: center; background: #f3f2f1; border: 1px solid #8a8886; border-radius: 50%; color: #323130; cursor: help; display: inline-flex; font-size: 0.78rem; font-weight: 800; height: 20px; justify-content: center; line-height: 1; width: 20px; }
        .validation-summary { background: #fff4ce; border: 1px solid #f3c950; color: #3b2f00; padding: 12px 14px; }
        .validation-summary strong { display: block; margin-bottom: 6px; }
        .validation-summary ul { margin: 0; padding-left: 20px; }
        .upload-box { align-items: start; border: 1px dashed #8a8886; display: grid; gap: 8px; justify-items: start; padding: 14px; }
        .upload-box input { border: 0; padding: 0; }
        .upload-rules { color: #605e5c; display: grid; font-size: 0.9rem; gap: 3px; }
        .choice-list { display: grid; gap: 9px; }
        .choice-list .choice { font-weight: 400; }
        .choice input[type="text"] { margin-left: 8px; max-width: 260px; }
        input::placeholder, textarea::placeholder { color: #7a7570; opacity: 0.78; }
        .request-layout { display: grid; grid-template-columns: minmax(0, 1fr) minmax(260px, 360px); gap: 16px; align-items: start; }
        .step-tabs { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 8px; }
        .step-tab { width: 100%; background: #e7f0e8; border: 1px solid #cad8cf; color: #20342f; }
        .step-tab[aria-current="step"] { background: #0f766e; color: white; }
        .form-step { min-height: 430px; }
        .step-actions { display: flex; justify-content: space-between; gap: 10px; }
        .step-actions button { background: #23564d; }
        .dynamic-note { margin: 0; color: #41564f; font-size: 0.92rem; }
        .resource-card { border: 1px solid #ddd7c8; background: #f8f5ed; padding: 12px; display: grid; gap: 10px; }
        .resource-card h3 { margin: 0; font-size: 1rem; color: #163832; }
        .estimate-preview { position: sticky; top: 16px; border: 1px solid #cad8cf; background: #e7f0e8; padding: 16px; display: grid; gap: 12px; }
        .estimate-preview h3 { margin: 0; color: #163832; }
        .estimate-total { font-size: 2rem; font-weight: 800; color: #163832; }
        .estimate-preview ul { margin: 0; padding-left: 20px; color: #20342f; }
        .estimate-preview li { margin: 4px 0; }
        label { display: grid; gap: 6px; font-weight: 600; }
        .choice { align-items: center; display: flex; gap: 8px; font-weight: 500; }
        input, textarea { font: inherit; padding: 10px; border: 1px solid #b8b09f; border-radius: 4px; }
        select { font: inherit; padding: 10px; border: 1px solid #b8b09f; border-radius: 4px; background: white; }
        textarea { min-height: 90px; }
        button { width: fit-content; border: 0; border-radius: 4px; background: #0f766e; color: white; padding: 10px 14px; font-weight: 700; cursor: pointer; }
        button[value="rejected"] { background: #9f1239; }
        .warning-action { background: #b45309; }
        dl { display: grid; grid-template-columns: minmax(180px, 280px) 1fr; gap: 8px 16px; }
        dt { font-weight: 700; color: #35504a; }
        dd { margin: 0; }
        .answer-section { background: #fffdf7; border: 1px solid #ddd7c8; margin: 16px 0; padding: 0; }
        .answer-section h3 { background: #e7f0e8; color: #20342f; margin: 0; padding: 10px 12px; }
        .answer-table { margin: 0; }
        .answer-table th { width: 34%; }
        .answer-table td { white-space: pre-wrap; word-break: break-word; }
        .empty-answer { color: #605e5c; }
        .summary { background: #fffdf7; border: 1px solid #d6cfbf; display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 0; margin-bottom: 18px; }
        .summary article { border-right: 1px solid #e2dccf; display: grid; gap: 4px; padding: 14px; }
        .summary article:last-child { border-right: 0; }
        .summary span { color: #605e5c; font-size: 0.78rem; font-weight: 900; letter-spacing: 0.06em; text-transform: uppercase; }
        .summary strong { color: #163832; font-size: 1.02rem; overflow-wrap: anywhere; }
        .summary small { color: #605e5c; font-weight: 700; }
        .workflow-stepper { background: #fffdf7; border: 1px solid #d6cfbf; display: grid; grid-template-columns: repeat(auto-fit, minmax(130px, 1fr)); gap: 0; margin: 0 0 18px; }
        .workflow-step { border-right: 1px solid #e2dccf; display: grid; gap: 6px; padding: 14px; }
        .workflow-step:last-child { border-right: 0; }
        .workflow-step span { color: #605e5c; font-size: 0.72rem; font-weight: 900; letter-spacing: 0.06em; text-transform: uppercase; }
        .workflow-step strong { color: #163832; }
        .workflow-step small { color: #605e5c; }
        .workflow-step.is-current { background: #163832; }
        .workflow-step.is-current span, .workflow-step.is-current strong, .workflow-step.is-current small { color: white; }
        .workflow-step.is-done { background: #e7f0e8; }
        .queue-status { background: #e7f0e8; border: 1px solid #cad8cf; color: #163832; display: inline-flex; font-size: 0.76rem; font-weight: 900; letter-spacing: 0.04em; padding: 5px 8px; text-transform: uppercase; white-space: nowrap; }
        .queue-status--estimate_choice, .queue-status--estimate_help_required,
        .queue-status--estimate_required { background: #fff8df; border-color: #e9cf79; color: #806017; }
        .queue-status--pending_finance { background: #e6f0ff; border-color: #b8cdf7; color: #1d4f91; }
        .queue-status--finance_approved, .queue-status--platform_delivery_estimate, .queue-status--waiting_cyber_approval, .queue-status--firewall_request, .queue-status--ado_setup, .queue-status--monitoring_setup { background: #e6f5ec; border-color: #b8dfc7; color: #0f5132; }
        .queue-status--delivered { background: #163832; border-color: #163832; color: white; }
        .queue-status--finance_rejected, .queue-status--withdrawn { background: #fff1f2; border-color: #fecdd3; color: #9f1239; }
        .next-action-link { font-weight: 800; }
        .next-step { background: #f8faf6; border: 1px solid #c9d6ce; box-shadow: 0 18px 48px rgba(22, 56, 50, 0.08); margin: 18px 0; padding: 18px; }
        .next-step h2 { margin-top: 0; }
        .choice-actions { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 14px; }
        .choice-actions article, .waiting-panel { background: #fffdf7; border: 1px solid #d6cfbf; display: grid; gap: 10px; padding: 16px; }
        .choice-actions strong, .waiting-panel strong { color: #163832; font-size: 1.05rem; }
        .choice-actions p, .waiting-panel p { color: #41564f; margin: 0; }
        .estimate-workbench { display: flex; flex-direction: column; gap: 16px; }
        .estimate-sidebar { display: flex; flex-wrap: wrap; gap: 12px; align-items: start; }
        .estimate-sidebar .estimate-totals { flex: 0 0 auto; }
        .estimate-note { background: #fffdf7; border: 1px solid #e2dccf; border-radius: 8px; font-size: 0.87rem; padding: 10px 14px; }
        .estimate-note strong { display: block; margin-bottom: 4px; }
        .workbench-copy { color: #41564f; margin: 0 0 10px; max-width: none; white-space: nowrap; }
        .estimate-sidebar { display: grid; gap: 12px; position: sticky; top: 18px; }
        .estimate-totals { display: grid; gap: 12px; margin: 0; }
        .estimate-totals article { background: #163832; border: 1px solid #163832; border-radius: 8px; color: white; display: grid; gap: 4px; padding: 15px 16px; }
        .estimate-totals article + article { background: #fffdf7; border-color: #d6cfbf; color: #17202a; }
        .estimate-totals span { color: #41564f; font-weight: 700; }
        .estimate-totals article:first-child span, .estimate-totals article:first-child strong { color: white; }
        .estimate-totals strong { color: #163832; font-size: 1.55rem; line-height: 1.1; }
        .estimate-totals small { color: #605e5c; }
        .estimate-note { background: #fffdf7; border: 1px solid #d6cfbf; border-radius: 8px; color: #41564f; padding: 14px; }
        .estimate-note p { margin: 6px 0 0; }
        .estimate-guidance { background: #fffdf7; border: 1px solid #d6cfbf; display: grid; grid-template-columns: 260px minmax(0, 1fr); gap: 12px; margin: 0 0 14px; padding: 12px; }
        .estimate-readiness { background: #163832; color: white; display: grid; gap: 5px; padding: 14px; }
        .estimate-readiness span, .guidance-grid span { font-size: 0.76rem; font-weight: 900; letter-spacing: 0.06em; text-transform: uppercase; }
        .estimate-readiness strong { color: white; font-size: 1.35rem; }
        .estimate-readiness p { color: #e7f0e8; margin: 0; }
        .guidance-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 8px; }
        .guidance-grid article { background: #f2f4ed; border: 1px solid #d8ded3; display: grid; gap: 4px; padding: 12px; }
        .guidance-grid strong { color: #163832; overflow-wrap: anywhere; }
        .guidance-grid small { color: #605e5c; }
        .estimate-form { background: #fffdf7; border: 1px solid #d6cfbf; border-radius: 8px; box-shadow: 0 12px 28px rgba(32, 52, 47, 0.08); margin-top: 0; overflow: hidden; padding: 0; }
        .estimate-form fieldset { border: 0; gap: 0; padding: 0; }
        .estimate-form legend { background: #fffdf7; color: #163832; display: block; font-size: 1rem; margin: 0; padding: 12px 18px 2px; width: calc(100% - 36px); }
        .estimate-form label { color: #263b36; font-size: 0.88rem; gap: 7px; }
        .calculator-toolbar { background: #fffdf7; border-bottom: 1px solid #e4dfd2; display: grid; grid-template-columns: minmax(170px, 320px); gap: 10px; padding: 10px 18px 12px; }
        .product-selector { align-items: end; background: #f2f4ed; border: 1px solid #d8ded3; border-radius: 8px; display: grid; grid-template-columns: minmax(220px, 1fr) auto; gap: 10px; margin: 10px 18px; padding: 10px 12px; }
        .estimate-recommendations { background: #fff8df; border: 1px solid #e9cf79; border-radius: 8px; display: grid; gap: 8px; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); margin: 0 18px 10px; padding: 10px 12px; }
        .estimate-recommendations > span { color: #806017; font-size: 0.76rem; font-weight: 900; grid-column: 1 / -1; letter-spacing: 0.06em; text-transform: uppercase; }
        .recommendation-card { background: #fffdf7; border: 1px solid #dfc765; color: #20342f; display: grid; gap: 4px; justify-items: start; min-height: 72px; padding: 10px; text-align: left; width: 100%; }
        .recommendation-card strong { color: #163832; }
        .recommendation-card small { color: #605e5c; line-height: 1.3; }
        .estimate-form select, .estimate-form input { padding: 8px 10px; }
        .estimate-form button { min-height: 34px; padding: 8px 12px; }
        .secondary-action { background: #23564d; }
        .ghost-action { background: #fffdf7; border: 1px solid #b7c6bd; color: #0f5b54; }
        .official-calculator-panel { background: #f8fbff; border: 1px solid #b9d3f4; border-radius: 8px; display: grid; gap: 10px; margin: 12px 18px 14px; padding: 12px; }
        .official-calculator-header { align-items: center; display: flex; gap: 12px; justify-content: space-between; }
        .official-calculator-header span { color: #1d4f91; display: block; font-size: 0.76rem; font-weight: 900; letter-spacing: 0.06em; text-transform: uppercase; }
        .official-calculator-header strong { color: #12325c; display: block; font-size: 1.05rem; }
        .official-calculator-actions { display: flex; flex-wrap: wrap; gap: 8px; justify-content: flex-end; }
        .calculator-instructions { counter-reset: calculator-step; display: grid; gap: 8px; grid-template-columns: repeat(3, minmax(0, 1fr)); list-style: none; margin: 0; padding: 0; }
        .calculator-instructions li { background: #ffffff; border: 1px solid #c9dcf6; border-radius: 8px; display: grid; gap: 4px; min-width: 0; padding: 10px 12px 10px 42px; position: relative; }
        .calculator-instructions li::before { align-items: center; background: #1d4f91; border-radius: 999px; color: #ffffff; content: counter(calculator-step); counter-increment: calculator-step; display: inline-flex; font-size: 0.8rem; font-weight: 900; height: 24px; justify-content: center; left: 10px; position: absolute; top: 10px; width: 24px; }
        .calculator-instructions strong { color: #12325c; font-size: 0.92rem; }
        .calculator-instructions span { color: #41564f; font-size: 0.82rem; line-height: 1.35; }
        .official-calculator-copy { min-height: 76px; resize: vertical; }
        .calculator-import-form { align-items: end; background: #edf5ff; border: 1px solid #c9dcf6; border-radius: 8px; display: grid; grid-template-columns: minmax(240px, 1fr) auto; gap: 10px; padding: 10px 12px; }
        .calculator-import-form label { color: #12325c; font-size: 0.88rem; font-weight: 800; }
        .calculator-import-form input { background: white; border-color: #b9d3f4; color: #17202a; margin-top: 6px; min-width: 0; width: 100%; }
        .calculator-import-form button { min-height: 36px; }
        .official-calculator-table { background: transparent; border-collapse: collapse; box-shadow: none; margin: 0; min-width: 640px; width: 100%; }
        .official-calculator-table th, .official-calculator-table td { border-bottom: 1px solid #d7e5f6; padding: 8px 10px; text-align: left; }
        .official-calculator-table thead th { background: #e6f0ff; color: #1d4f91; font-size: 0.76rem; letter-spacing: 0.04em; text-transform: uppercase; }
        .official-calculator-table tbody th { color: #12325c; }
        .estimate-submit-form { display: flex; justify-content: flex-end; margin-top: 12px; }
        .estimate-submit-form button { min-width: 240px; }
        .number-stepper { align-items: center; display: grid; grid-template-columns: 30px 68px 30px auto; gap: 5px; }
        .number-stepper input { min-width: 0; text-align: center; }
        .number-stepper span { color: #605e5c; font-weight: 700; white-space: nowrap; }
        .stepper-button { min-height: 30px; padding: 0; width: 30px; }
        .estimate-actions { background: #fffdf7; border-top: 1px solid #ddd7c8; display: flex; flex-wrap: wrap; gap: 10px; justify-content: flex-end; padding: 10px 18px; }
        .estimate-actions button { min-width: 190px; }
        .calculator-table-wrapper { overflow-x: auto; -webkit-overflow-scrolling: touch; }
        .calculator-table { background: transparent; border-collapse: separate; border-spacing: 0 6px; box-shadow: none; margin: 0 18px 10px; min-width: 680px; width: calc(100% - 36px); }
        .calculator-table thead th { background: transparent; border-bottom: 1px solid #d8ded3; color: #56665f; font-size: 0.76rem; letter-spacing: 0.04em; padding: 0 10px 6px; text-transform: uppercase; }
        .calculator-table tbody tr { background: #fff; box-shadow: 0 0 0 1px #d8ded3; }
        .calculator-table tbody th { background: #fff; color: #163832; font-size: 0.95rem; }
        .calculator-table tbody th:first-child { border-bottom-left-radius: 8px; border-top-left-radius: 8px; }
        .calculator-table tbody td:last-child { border-bottom-right-radius: 8px; border-top-right-radius: 8px; text-align: right; }
        .calculator-table th:first-child { width: 130px; }
        .calculator-table select { max-width: 200px; width: 100%; }
        .calculator-table td, .calculator-table th { border-bottom: 0; padding: 8px 10px; vertical-align: middle; }
        .sku-cell { max-width: 240px; }
        .sku-price-badge { color: #0a5e36; display: block; font-size: 0.73rem; font-weight: 700; margin-top: 3px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 200px; }
        .vm-picker-cell { min-width: 340px; }
        .vm-picker-filters { display: flex; flex-wrap: wrap; gap: 6px 10px; margin-bottom: 6px; }
        .vm-picker-filters label { align-items: center; display: flex; font-size: 0.8rem; font-weight: 700; gap: 4px; white-space: nowrap; }
        .vm-picker-filters select { font-size: 0.8rem; max-width: 130px; padding: 2px 4px; }
        .vm-instance-row { align-items: center; display: flex; gap: 8px; }
        .vm-instance-row select { flex: 1; min-width: 180px; }
        .calculator-table [data-empty-estimate] td { background: #fff; border-radius: 8px; color: #605e5c; font-weight: 600; padding: 18px; text-align: center; }
        .usage-label { color: #56665f; display: block; font-size: 0.76rem; font-weight: 900; letter-spacing: 0.04em; margin-bottom: 4px; text-transform: uppercase; }
        .compact-panel h2 { margin-top: 0; }
        .finance-decision-panel { background: #f8faf6; border-color: #c9d6ce; box-shadow: 0 18px 48px rgba(22, 56, 50, 0.08); }
        .finance-decision-panel .panel-heading { border-bottom: 1px solid #d8ded3; margin: 0 0 16px; padding-bottom: 12px; }
        .finance-decision-form { background: transparent; border: 0; gap: 16px; padding: 0; }
        .finance-decision-grid { display: grid; gap: 14px; grid-template-columns: minmax(0, 1fr) minmax(240px, 320px); }
        .finance-decision-form label { color: #263b36; font-size: 0.92rem; }
        .finance-decision-form label span { color: #163832; font-size: 0.9rem; font-weight: 900; letter-spacing: 0.04em; text-transform: uppercase; }
        .finance-decision-form textarea, .finance-decision-form input { background: #fffdf7; border-color: #c3ccbf; box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.7); }
        .finance-decision-form textarea { min-height: 132px; resize: vertical; }
        .finance-action-row { align-items: center; background: #fffdf7; border: 1px solid #d8ded3; display: flex; gap: 14px; justify-content: space-between; padding: 12px; }
        .finance-action-row p { color: #41564f; font-weight: 700; margin: 0; }
        .finance-action-row div { display: flex; flex-wrap: wrap; gap: 10px; justify-content: flex-end; }
        .finance-action-row button { min-width: 118px; }
        .approve-action { background: #0f766e; }
        .reject-action { background: #9f1239; }
        .finance-decision-summary { background: #fffdf7; border: 1px solid #d8ded3; display: grid; gap: 5px; padding: 14px; }
        .finance-decision-summary span { color: #605e5c; font-size: 0.76rem; font-weight: 900; letter-spacing: 0.06em; text-transform: uppercase; }
        .finance-decision-summary strong { color: #163832; font-size: 1.1rem; text-transform: capitalize; }
        .submission-management-panel { scroll-margin-top: 24px; }
        .submission-management-grid { align-items: start; display: grid; gap: 14px; grid-template-columns: minmax(0, 1fr) auto auto; }
        .submission-edit-disclosure { min-width: 0; }
        .submission-edit-disclosure summary { align-items: center; background: #0f766e; color: #fff; cursor: pointer; display: inline-flex; font-weight: 800; justify-content: center; list-style: none; min-height: 40px; padding: 0 14px; }
        .submission-edit-disclosure summary::-webkit-details-marker { display: none; }
        .submission-edit-disclosure[open] { display: grid; gap: 14px; }
        .submission-edit-form, .submission-delete-form, .submission-withdraw-form { background: #fffdf7; }
        .submission-edit-form { margin-top: 12px; max-width: none; width: 100%; }
        .compact-form-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
        .submission-delete-form { align-content: start; border-color: #fecdd3; }
        .submission-withdraw-form { align-content: start; border-color: #fbbf24; }
        .submission-delete-compact { border: 0; padding: 0; }
        .submission-delete-form strong, .submission-withdraw-form strong { color: #9f1239; font-size: 1.05rem; }
        .submission-delete-form p, .submission-withdraw-form p { color: #605e5c; margin: 0; }
        .danger-action { background: #9f1239; }
        .cost-breakdown-table td small { color: #605e5c; display: block; font-weight: 700; margin-top: 3px; }
        .cost-breakdown-table .table-kicker { color: #56665f; display: block; font-size: 0.72rem; font-weight: 900; letter-spacing: 0.04em; margin-bottom: 3px; text-transform: uppercase; }
        .cost-breakdown-table td strong { display: block; }
        .cost-breakdown-table .money-alt { color: #605e5c; display: block; font-weight: 700; margin-top: 2px; }
        .assumption-list { color: #41564f; margin-bottom: 0; }
        [hidden] { display: none !important; }
        @media (max-width: 760px) {
          body { padding: 16px; }
          .hero, .panel-heading, .request-hero { display: block; }
          .metrics { grid-template-columns: repeat(2, minmax(0, 1fr)); }
          .summary, .form-grid, .choice-grid, .request-layout, .step-tabs, .calculator-toolbar, .product-selector, .calculator-instructions, .estimate-totals, .estimate-workbench, .estimate-guidance, .guidance-grid, .choice-actions, .role-card-grid { grid-template-columns: 1fr; }
          .submission-management-grid, .compact-form-grid { grid-template-columns: 1fr; }
          .finance-decision-grid { grid-template-columns: 1fr; }
          .finance-action-row { align-items: stretch; display: grid; }
          .finance-action-row div { justify-content: stretch; }
          .finance-action-row button { flex: 1; }
          .summary article { border-right: 0; border-bottom: 1px solid #e2dccf; }
          .summary article:last-child { border-bottom: 0; }
          .form-step { min-height: 0; }
          .workbench-copy { white-space: normal; }
          .estimate-preview, .estimate-sidebar { position: static; }
          table { display: block; overflow-x: auto; }
          dl { grid-template-columns: 1fr; }
        }
      </style>
    </head>
    <body><main>${body}</main></body>
  </html>`;
}

type NativeRequestFormOptions = {
  action?: string;
  submitLabel?: string;
  initialAnswers?: Record<string, unknown>;
  returnRole?: PortalRole;
  intro?: string;
  formClass?: string;
};

function renderNativeRequestForm(csrfToken: string, cspNonce: string, options: NativeRequestFormOptions = {}): string {
  const action = options.action ?? "/requests";
  const submitLabel = options.submitLabel ?? "Submit";
  const intro = options.intro ?? "Hi, Godson. When you submit this form, the owner will see your name and email address.";
  const formClass = options.formClass ?? "ms-form";
  const initialAnswers = options.initialAnswers ?? {};

  return `<form class="${escapeHtml(formClass)}" method="post" action="${escapeHtml(action)}" data-portal-request-form novalidate>
    ${renderCsrfInput(csrfToken)}
    ${options.returnRole ? renderReturnRoleInput(options.returnRole) : ""}
    <p class="ms-form-intro">${escapeHtml(intro)}</p>
    <p class="required-note">* Required. Conditional required fields appear after your selections.</p>
    <div class="validation-summary" data-validation-summary hidden aria-live="polite"></div>

    <fieldset class="form-section">
      <legend>Project Details</legend>

      <section class="form-question" data-question>
        <label><span class="question-title"><span class="question-number"></span>Project Name <span class="required-mark">*</span></span><span class="question-type">Single line text.</span><input name="project_name" placeholder="Enter your answer" required data-required-when-visible /></label>
      </section>
      <section class="form-question" data-question>
        <label><span class="question-title"><span class="question-number"></span>Project Description <span class="required-mark">*</span></span><span class="question-type">Multi Line Text.</span><textarea name="project_description" placeholder="Enter your answer" required data-required-when-visible></textarea></label>
      </section>
      <section class="form-question" data-question>
        <label><span class="question-title"><span class="question-number"></span>Project Owner/ Developer Name <span class="required-mark">*</span></span><span class="question-type">Single line text.</span><input name="project_owner_developer_name" placeholder="Enter your answer" required data-required-when-visible /></label>
      </section>
      <section class="form-question" data-question>
        <label><span class="question-title"><span class="question-number"></span>Project Manager Name</span><span class="question-type">Single line text.</span><input name="project_manager_name" placeholder="Enter your answer" /></label>
      </section>
      <section class="form-question" data-question>
        <span class="question-title"><span class="question-number"></span>Design Document/ Project Document <span class="question-type">(Non-anonymous question)</span></span>
        <span class="question-type">Upload File.</span>
        <div class="upload-box">
          <input type="file" name="design_document" />
          <div class="upload-rules">
            <span>File number limit: 1</span>
            <span>Single file size limit: 100MB</span>
            <span>Allowed file types: Word, Excel, PPT, PDF, Image, Video, Audio</span>
          </div>
        </div>
      </section>
      <section class="form-question" data-question>
        <span class="question-title"><span class="question-number"></span>Urgency</span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Urgency">
          <label class="choice"><input type="radio" name="urgency" value="High-within few days" /> High-within few days</label>
          <label class="choice"><input type="radio" name="urgency" value="Medium- within a few weeks" /> Medium- within a few weeks</label>
          <label class="choice"><input type="radio" name="urgency" value="Low- time permitting" /> Low- time permitting</label>
        </div>
      </section>
      <section class="form-question" data-question>
        <label><span class="question-title"><span class="question-number"></span>Expected Delivery Date</span><span class="question-type">Date.</span><input type="date" name="expected_delivery_date" /></label>
      </section>
      <section class="form-question" data-question>
        <label><span class="question-title"><span class="question-number"></span>Go-live Date</span><span class="question-type">Date.</span><input type="date" name="go_live_date" /></label>
      </section>
      <section class="form-question" data-question>
        <span class="question-title"><span class="question-number"></span>Service principal / App registration <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Service principal / App registration">
          <label class="choice"><input type="radio" name="service_principal_app_registration" value="Yes" required data-required-when-visible /> Yes</label>
          <label class="choice"><input type="radio" name="service_principal_app_registration" value="No" /> No</label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="service_principal_app_registration:Yes" data-required-group="app_registration_with">
        <span class="question-title"><span class="question-number"></span>App registration with <span class="required-mark">*</span></span>
        <span class="question-type">Multiple choice.</span>
        <div class="choice-list" role="group" aria-label="App registration with">
          <label class="choice"><input type="checkbox" name="app_registration_with" value="Secret / Certificate" /> Secret / Certificate</label>
          <label class="choice"><input type="checkbox" name="app_registration_with" value="Redirect URL" /> Redirect URL</label>
          <label class="choice"><input type="checkbox" name="app_registration_with" value="API Permission" /> API Permission</label>
          <label class="choice"><input type="checkbox" name="app_registration_with" value="Other" /> <input name="app_registration_with_other" placeholder="Other" data-other-for="app_registration_with" /></label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="service_principal_app_registration:Yes|No">
        <span class="question-title"><span class="question-number"></span>Require Azure Resource <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Require Azure Resource">
          <label class="choice"><input type="radio" name="require_azure_resource" value="Yes" required data-required-when-visible /> Yes</label>
          <label class="choice"><input type="radio" name="require_azure_resource" value="No" /> No</label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <span class="question-title"><span class="question-number"></span>Project Type <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Project Type">
          <label class="choice"><input type="radio" name="project_type" value="New Project" data-required-when-visible /> New Project</label>
          <label class="choice"><input type="radio" name="project_type" value="Enhance Existing project" /> Enhance Existing project</label>
          <label class="choice"><input type="radio" name="project_type" value="Migration Project" /> Migration Project</label>
          <label class="choice"><input type="radio" name="project_type" value="POC" /> POC</label>
          <label class="choice"><input type="radio" name="project_type" value="Research Project" /> Research Project</label>
          <label class="choice"><input type="radio" name="project_type" value="Other" /> <input name="project_type_other" placeholder="Other" data-other-for="project_type" /></label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="project_type:Enhance Existing project|Migration Project">
        <label><span class="question-title"><span class="question-number"></span>Existing Project Name</span><span class="question-type">Single line text.</span><input name="existing_project_name" placeholder="Enter your answer" /></label>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <label><span class="question-title"><span class="question-number"></span>Department <span class="required-mark">*</span></span><span class="question-type">Single line text.</span><input name="department" placeholder="Enter your answer" data-required-when-visible /></label>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <label><span class="question-title"><span class="question-number"></span>Cost Centre - Code (https://autuni.sharepoint.com/:x:/s/Azure2.0/IQBs0_CyhejZTbq6Umixz4U5Abvnp5o0-dLL7_BRTqgkC94?e=RIVZTf) <span class="required-mark">*</span></span><span class="question-type">Single line text.</span><input name="cost_centre_code" placeholder="Enter your answer" data-required-when-visible /></label>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <span class="question-title"><span class="question-number"></span>Environments <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Environments">
          <label class="choice"><input type="radio" name="environments" value="Dev, Test, Stage, Prod" data-required-when-visible /> Dev, Test, Stage, Prod</label>
          <label class="choice"><input type="radio" name="environments" value="Test, Stage, Prod" /> Test, Stage, Prod</label>
          <label class="choice"><input type="radio" name="environments" value="Stage, Prod" /> Stage, Prod</label>
          <label class="choice"><input type="radio" name="environments" value="Other" /> <input name="environments_other" placeholder="Other" data-other-for="environments" /></label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <span class="question-title"><span class="question-number"></span>Application Criticality <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Application Criticality">
          <label class="choice"><input type="radio" name="application_criticality" value="Mission Critical / Tier 0" data-required-when-visible /> Mission Critical / Tier 0</label>
          <label class="choice"><input type="radio" name="application_criticality" value="Business Critical / Tier 1" /> Business Critical / Tier 1</label>
          <label class="choice"><input type="radio" name="application_criticality" value="Standard / Tier 2" /> Standard / Tier 2</label>
          <label class="choice"><input type="radio" name="application_criticality" value="Non-critical / POC" /> Non-critical / POC</label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <span class="question-title"><span class="question-number"></span>Disaster Recovery Required <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Disaster Recovery Required">
          <label class="choice"><input type="radio" name="disaster_recovery_required" value="Yes" data-required-when-visible /> Yes</label>
          <label class="choice"><input type="radio" name="disaster_recovery_required" value="No" /> No</label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <label><span class="question-title"><span class="question-number"></span>DR / Criticality Notes</span><span class="question-type">Multi Line Text.</span><textarea name="dr_criticality_notes" placeholder="Example: Critical customer-facing app; RTO 4 hours; RPO 15 minutes; active/passive DR across Australia East and Australia Southeast."></textarea></label>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <span class="question-title"><span class="question-number"></span>Network Access <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Network Access">
          <label class="choice"><input type="radio" name="network_access" value="Private" data-required-when-visible /> Private</label>
          <label class="choice"><input type="radio" name="network_access" value="Public" /> Public</label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <span class="question-title"><span class="question-number"></span>Require Domain <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Require Domain">
          <label class="choice"><input type="radio" name="require_domain" value="Yes" data-required-when-visible /> Yes</label>
          <label class="choice"><input type="radio" name="require_domain" value="No" /> No</label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="require_domain:Yes">
        <label><span class="question-title"><span class="question-number"></span>Domain Name(s)</span><span class="question-type">Single line text.</span><input name="domain_names" placeholder="Enter your answer" /></label>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes" data-required-group="integration">
        <span class="question-title"><span class="question-number"></span>Integration <span class="required-mark">*</span></span>
        <span class="question-type">Multiple choice.</span>
        <div class="choice-list" role="group" aria-label="Integration">
          <label class="choice"><input type="checkbox" name="integration" value="Azure to On-Prem" /> Azure to On-Prem</label>
          <label class="choice"><input type="checkbox" name="integration" value="On-Prem to Azure" /> On-Prem to Azure</label>
          <label class="choice"><input type="checkbox" name="integration" value="Azure to Third Party" /> Azure to Third Party</label>
          <label class="choice"><input type="checkbox" name="integration" value="Azure to Third Party" /> Azure to Third Party</label>
          <label class="choice"><input type="checkbox" name="integration" value="Azure to PowerBi / Fabric" /> Azure to PowerBi / Fabric</label>
          <label class="choice"><input type="checkbox" name="integration" value="Other" /> <input name="integration_other" placeholder="Other" data-other-for="integration" /></label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <label><span class="question-title"><span class="question-number"></span>Destination / Source IP(s) with port</span><span class="question-type">Multi Line Text.</span><textarea name="destination_source_ips_ports" placeholder="Enter your answer"></textarea></label>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <span class="question-title"><span class="question-number"></span>Platform Monitoring Required <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Platform Monitoring Required">
          <label class="choice"><input type="radio" name="platform_monitoring_required" value="Yes" data-required-when-visible /> Yes</label>
          <label class="choice"><input type="radio" name="platform_monitoring_required" value="No" /> No</label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="require_azure_resource:Yes">
        <span class="question-title"><span class="question-number"></span>Code Deployment <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Code Deployment">
          <label class="choice"><input type="radio" name="code_deployment" value="Yes" data-required-when-visible /> Yes</label>
          <label class="choice"><input type="radio" name="code_deployment" value="No" /> No</label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="code_deployment:Yes">
        <span class="question-title"><span class="question-number"></span>Do you have existing ADO (Azure DevOps Org) <span class="required-mark">*</span></span>
        <span class="question-type">Single choice.</span>
        <div class="choice-list" role="radiogroup" aria-label="Do you have existing ADO (Azure DevOps Org)">
          <label class="choice"><input type="radio" name="existing_ado_org" value="Yes" data-required-when-visible /> Yes</label>
          <label class="choice"><input type="radio" name="existing_ado_org" value="No" /> No</label>
        </div>
      </section>
      <section class="form-question" data-question data-show-when="existing_ado_org:Yes">
        <label><span class="question-title"><span class="question-number"></span>ADO / Project name</span><span class="question-type">Single line text.</span><input name="ado_project_name" placeholder="Enter your answer" /></label>
      </section>
      <section class="form-question" data-question data-show-when="existing_ado_org:Yes|No">
        <label><span class="question-title"><span class="question-number"></span>Preferred Project name within ADO</span><span class="question-type">Single line text.</span><input name="preferred_ado_project_name" placeholder="Enter your answer" /></label>
      </section>
    </fieldset>

    <button type="submit">${escapeHtml(submitLabel)}</button>
  </form>
  <script nonce="${escapeHtml(cspNonce)}">
    const form = document.querySelector('[data-portal-request-form]');
    const initialAnswers = ${scriptJson(initialAnswers)};
    const conditionalFields = [...document.querySelectorAll('[data-show-when]')];
    const questions = [...document.querySelectorAll('[data-question]')];
    const validationSummary = document.querySelector('[data-validation-summary]');
    const unsafeTextPattern = new RegExp('<\\\\/?\\\\s*script|javascript:|data:text/html|onerror\\\\s*=|onload\\\\s*=', 'i');
    const helpTextByField = {
      project_name: 'Use the short business project name that finance and platform teams will recognize.',
      project_description: 'Describe the business outcome, scope, and what the Azure platform must support.',
      project_owner_developer_name: 'Name of the person accountable for technical follow-up.',
      project_manager_name: 'Optional project manager or delivery lead name.',
      design_document: 'Attach the design or project document when available. The current local portal records the request; file storage can be added next.',
      urgency: 'Choose the expected delivery pressure. High should mean work is needed within a few days.',
      expected_delivery_date: 'Use the calendar picker to choose the requested delivery date.',
      go_live_date: 'Use the calendar picker if the production date is known.',
      service_principal_app_registration: 'Select Yes when an app registration, service principal, secret, certificate, redirect URL, or API permission is needed.',
      app_registration_with: 'Pick every app-registration item required for the request.',
      require_azure_resource: 'Select Yes when Azure infrastructure needs to be created or changed.',
      project_type: 'Choose the request category. Existing and migration projects ask for the existing project name.',
      existing_project_name: 'Provide the current project name if this is an enhancement or migration.',
      department: 'Business department or team requesting the work.',
      cost_centre_code: 'Cost centre that finance should use for approval and chargeback.',
      environments: 'Select the environments that need infrastructure.',
      application_criticality: 'Classify business impact so finance and platform teams can plan availability, support, and recovery expectations.',
      disaster_recovery_required: 'Select Yes when the workload needs a formal recovery design, such as paired region, backup restore, active/passive, or active/active.',
      dr_criticality_notes: 'Capture DR and criticality expectations. Use the shadow example as a format guide.',
      network_access: 'Private means restricted network access; Public means internet-facing access is expected.',
      require_domain: 'Select Yes if DNS/domain names are needed.',
      domain_names: 'List expected domain names, separated by commas or new lines.',
      integration: 'Select all systems that must connect to this Azure workload.',
      destination_source_ips_ports: 'List source and destination IPs, hostnames, and ports. One entry per line is easiest to review.',
      platform_monitoring_required: 'Select Yes when platform monitoring, alerting, or logging should be set up.',
      code_deployment: 'Select Yes when Azure DevOps project/repo/pipeline setup is needed.',
      existing_ado_org: 'Select Yes if an Azure DevOps organization or project already exists.',
      ado_project_name: 'Existing Azure DevOps organization/project name.',
      preferred_ado_project_name: 'Preferred name for the Azure DevOps project if a new one is needed.'
    };
    const textRulesByField = {
      project_name: { minLength: 3, maxLength: 120 },
      project_description: { minLength: 10, maxLength: 2000 },
      project_owner_developer_name: { minLength: 2, maxLength: 120 },
      project_manager_name: { maxLength: 120 },
      app_registration_with_other: { maxLength: 160 },
      project_type_other: { maxLength: 160 },
      existing_project_name: { maxLength: 160 },
      department: { minLength: 2, maxLength: 120 },
      cost_centre_code: { minLength: 2, maxLength: 60, pattern: '^[A-Za-z0-9 ._\\-]+$', title: 'Use letters, numbers, spaces, dots, underscores, or hyphens.' },
      environments_other: { maxLength: 160 },
      dr_criticality_notes: { maxLength: 1200 },
      domain_names: { maxLength: 500 },
      integration_other: { maxLength: 160 },
      destination_source_ips_ports: { maxLength: 1200 },
      ado_project_name: { maxLength: 160 },
      preferred_ado_project_name: { maxLength: 160 }
    };

    function selectedValue(name) {
      const checked = form.querySelector('[name="' + name + '"]:checked');
      return checked ? checked.value : form.elements[name]?.value;
    }
    function applyInitialAnswers() {
      for (const [name, value] of Object.entries(initialAnswers)) {
        const controls = [...form.querySelectorAll('[name="' + name + '"]')];
        if (!controls.length) continue;
        const values = Array.isArray(value) ? value.map(String) : [String(value ?? '')];
        for (const control of controls) {
          if (control.type === 'file') continue;
          if (control.type === 'radio') {
            control.checked = values.includes(control.value);
            continue;
          }
          if (control.type === 'checkbox') {
            control.checked = values.includes(control.value);
            continue;
          }
          control.value = values[0] ?? '';
        }
      }
    }
    function setQuestionEnabled(group, enabled) {
      group.hidden = !enabled;
      for (const field of group.querySelectorAll('input, textarea')) {
        field.disabled = !enabled;
      }
    }
    function updateConditionalFields() {
      for (const field of conditionalFields) {
        const [name, value] = field.dataset.showWhen.split(':');
        const visible = value.split('|').includes(selectedValue(name));
        setQuestionEnabled(field, visible);
      }
      for (const question of questions) {
        const visible = !question.hidden;
        for (const input of question.querySelectorAll('input, textarea')) {
          input.required = visible && input.hasAttribute('data-required-when-visible');
        }
      }
    }
    function questionName(control) {
      const title = control.closest('[data-question]')?.querySelector('.question-title');
      if (!title) {
        return control.name;
      }
      const titleClone = title.cloneNode(true);
      for (const icon of titleClone.querySelectorAll('.info-icon')) {
        icon.remove();
      }
      return titleClone.textContent.replace(/^\\s*\\d+\\.\\s*/, '').replace(/\\*/g, '').replace(/\\s+/g, ' ').trim();
    }
    function addHelpIcons() {
      for (const question of questions) {
        const control = question.querySelector('input[name], textarea[name]');
        const title = question.querySelector('.question-title');
        if (!control || !title || title.querySelector('.info-icon')) {
          continue;
        }
        const helpText = helpTextByField[control.name];
        if (!helpText) {
          continue;
        }
        const icon = document.createElement('span');
        icon.className = 'info-icon';
        icon.tabIndex = 0;
        icon.role = 'img';
        icon.setAttribute('aria-label', 'Help: ' + helpText);
        icon.title = helpText;
        icon.textContent = '?';
        title.append(icon);
      }
    }
    function applyValidationRules() {
      for (const [name, rules] of Object.entries(textRulesByField)) {
        for (const control of form.querySelectorAll('[name="' + name + '"]')) {
          if (rules.minLength) control.minLength = rules.minLength;
          if (rules.maxLength) control.maxLength = rules.maxLength;
          if (rules.pattern) control.pattern = rules.pattern;
          if (rules.title) control.title = rules.title;
        }
      }
      const upload = form.querySelector('[name="design_document"]');
      if (upload) {
        upload.accept = '.doc,.docx,.xls,.xlsx,.ppt,.pptx,.pdf,image/*,video/*,audio/*';
      }
    }
    function visibleInputs() {
      return [...form.querySelectorAll('input, textarea')].filter((control) => !control.disabled && !control.closest('[hidden]'));
    }
    function validateForm(event) {
      const errors = [];
      for (const control of visibleInputs()) {
        if ((control.type === 'radio' || control.type === 'checkbox') && !control.required) {
          continue;
        }
        if (!control.checkValidity()) {
          errors.push(questionName(control) + ': ' + control.validationMessage);
          continue;
        }
        if ((control.tagName === 'TEXTAREA' || control.type === 'text') && unsafeTextPattern.test(control.value)) {
          errors.push(questionName(control) + ': remove script, HTML event, or javascript-like content.');
        }
      }
      for (const group of form.querySelectorAll('[data-required-group]:not([hidden])')) {
        const name = group.dataset.requiredGroup;
        if (!form.querySelector('[name="' + name + '"]:checked')) {
          errors.push(questionName(group.querySelector('[name="' + name + '"]')) + ': choose at least one option.');
        }
      }
      if (errors.length) {
        event.preventDefault();
        validationSummary.hidden = false;
        validationSummary.innerHTML = '<strong>Please fix these fields before submitting:</strong><ul>' + errors.map((error) => '<li>' + error + '</li>').join('') + '</ul>';
        validationSummary.scrollIntoView({ block: 'center', behavior: 'smooth' });
        return;
      }
      validationSummary.hidden = true;
      validationSummary.replaceChildren();
    }
    function updateOtherFields() {
      for (const input of form.querySelectorAll('[data-other-for]')) {
        const owner = input.dataset.otherFor;
        const otherChecked = Boolean(form.querySelector('[name="' + owner + '"][value="Other"]:checked'));
        input.disabled = !otherChecked;
        input.required = otherChecked;
      }
    }
    function updateQuestionNumbers() {
      let number = 1;
      for (const question of questions) {
        const label = question.querySelector('.question-number');
        if (!question.hidden && label) {
          label.textContent = number + '.';
          number += 1;
        }
      }
    }
    function validateRequiredGroups(event) {
      for (const group of form.querySelectorAll('[data-required-group]:not([hidden])')) {
        const name = group.dataset.requiredGroup;
        if (!form.querySelector('[name="' + name + '"]:checked')) {
          event.preventDefault();
          group.querySelector('[name="' + name + '"]')?.focus();
          return;
        }
      }
    }
    function updateDynamicForm(event) {
      const target = event?.target;
      const preserveScroll = (event?.type === 'input' || event?.type === 'change') && (target?.type === 'radio' || target?.type === 'checkbox');
      const anchorQuestion = preserveScroll ? target.closest('[data-question]') : null;
      const previousTop = anchorQuestion ? anchorQuestion.getBoundingClientRect().top : null;
      const previousScrollY = window.scrollY;
      updateConditionalFields();
      updateOtherFields();
      updateQuestionNumbers();
      if (preserveScroll) {
        const restorePosition = () => {
          if (anchorQuestion && previousTop !== null) {
            window.scrollBy({ top: anchorQuestion.getBoundingClientRect().top - previousTop, behavior: 'auto' });
            return;
          }
          window.scrollTo({ top: previousScrollY, behavior: 'auto' });
        };
        restorePosition();
        requestAnimationFrame(restorePosition);
        setTimeout(restorePosition, 0);
        setTimeout(restorePosition, 120);
      }
    }
    function setupFormShortcut() {
      for (const link of document.querySelectorAll('a[href="#request-form"]')) {
        link.addEventListener('click', (event) => {
          event.preventDefault();
          document.querySelector('#request-form')?.scrollIntoView({ block: 'start', behavior: 'smooth' });
          history.replaceState(null, '', location.pathname + location.search);
        });
      }
      for (const link of document.querySelectorAll('[data-top-shortcut]')) {
        link.addEventListener('click', (event) => {
          if (location.pathname !== '/') {
            return;
          }
          event.preventDefault();
          history.replaceState(null, '', '/');
          window.scrollTo({ top: 0, behavior: 'smooth' });
        });
      }
    }
    form.addEventListener('change', updateDynamicForm);
    form.addEventListener('input', updateDynamicForm);
    form.addEventListener('submit', validateForm);
    applyInitialAnswers();
    addHelpIcons();
    applyValidationRules();
    setupFormShortcut();
    updateDynamicForm();
  </script>`;
}

const answerSections: { title: string; keys: string[] }[] = [
  {
    title: "Project Details",
    keys: [
      "project_name",
      "project_description",
      "project_owner_developer_name",
      "project_manager_name",
      "design_document",
      "urgency",
      "expected_delivery_date",
      "go_live_date"
    ]
  },
  {
    title: "Identity and Azure Resource",
    keys: [
      "service_principal_app_registration",
      "app_registration_with",
      "require_azure_resource",
      "project_type",
      "existing_project_name",
      "department",
      "cost_centre_code",
      "environments",
      "application_criticality",
      "disaster_recovery_required",
      "dr_criticality_notes",
      "network_access",
      "require_domain",
      "domain_names",
      "integration",
      "destination_source_ips_ports",
      "platform_monitoring_required"
    ]
  },
  {
    title: "Cost Estimate Inputs",
    keys: [
      "azure_region",
      "azure_resource_services",
      "monthly_runtime_hours",
      "storage_gb_per_environment",
      "estimated_outbound_gb_month",
      ...estimateServiceCatalog.flatMap((service) => [`service_${service.key}_include`, `service_${service.key}_sku`, `service_${service.key}_count`])
    ]
  },
  {
    title: "Code Deployment and ADO",
    keys: ["code_deployment", "existing_ado_org", "ado_project_name", "preferred_ado_project_name"]
  }
];

const answerLabels = new Map<string, string>([
  ["project_name", "Project Name"],
  ["project_description", "Project Description"],
  ["project_owner_developer_name", "Project Owner/ Developer Name"],
  ["project_manager_name", "Project Manager Name"],
  ["design_document", "Design Document/ Project Document"],
  ["urgency", "Urgency"],
  ["expected_delivery_date", "Expected Delivery Date"],
  ["go_live_date", "Go-live Date"],
  ["service_principal_app_registration", "Service principal / App registration"],
  ["app_registration_with", "App registration with"],
  ["require_azure_resource", "Require Azure Resource"],
  ["project_type", "Project Type"],
  ["existing_project_name", "Existing Project Name"],
  ["department", "Department"],
  ["cost_centre_code", "Cost Centre - Code"],
  ["environments", "Environments"],
  ["application_criticality", "Application Criticality"],
  ["disaster_recovery_required", "Disaster Recovery Required"],
  ["dr_criticality_notes", "DR / Criticality Notes"],
  ["network_access", "Network Access"],
  ["require_domain", "Require Domain"],
  ["domain_names", "Domain Name(s)"],
  ["integration", "Integration"],
  ["destination_source_ips_ports", "Destination / Source IP(s) with port"],
  ["platform_monitoring_required", "Platform Monitoring Required"],
  ["azure_region", "Azure Region"],
  ["azure_resource_services", "Azure Services"],
  ["monthly_runtime_hours", "Monthly Runtime Hours"],
  ["storage_gb_per_environment", "Storage GB per Environment"],
  ["estimated_outbound_gb_month", "Outbound GB per Month"],
  ["code_deployment", "Code Deployment"],
  ["existing_ado_org", "Do you have existing ADO (Azure DevOps Org)"],
  ["ado_project_name", "ADO / Project name"],
  ["preferred_ado_project_name", "Preferred Project name within ADO"]
]);

for (const service of estimateServiceCatalog) {
  answerLabels.set(`service_${service.key}_include`, `${service.label} Included`);
  answerLabels.set(`service_${service.key}_sku`, `${service.label} SKU`);
  answerLabels.set(`service_${service.key}_count`, `${service.label} Count`);
  answerLabels.set(`service_${service.key}_usage`, `${service.label} ${service.usage.label}`);
}

function renderAnswerTables(answers: Record<string, unknown>): string {
  const renderedKeys = new Set<string>();
  const sections = answerSections
    .map((section) => {
      const rows = section.keys
        .map((key) => {
          const value = displayAnswerValue(key, answers);
          if (!value) {
            return "";
          }
          renderedKeys.add(key);
          return `<tr><th scope="row">${escapeHtml(answerLabels.get(key) ?? titleizeKey(key))}</th><td>${escapeHtml(value)}</td></tr>`;
        })
        .join("");
      return rows
        ? `<section class="answer-section"><h3>${escapeHtml(section.title)}</h3><table class="answer-table"><tbody>${rows}</tbody></table></section>`
        : "";
    })
    .join("");

  const extraRows = Object.entries(answers)
    .filter(([key]) => !renderedKeys.has(key) && !isEstimateServiceField(key) && !key.endsWith("_other") && key !== "submission_source")
    .map(([key, value]) => {
      const formatted = formatValue(value);
      return formatted
        ? `<tr><th scope="row">${escapeHtml(titleizeKey(key))}</th><td>${escapeHtml(formatted)}</td></tr>`
        : "";
    })
    .join("");
  const extraSection = extraRows
    ? `<section class="answer-section"><h3>Additional Answers</h3><table class="answer-table"><tbody>${extraRows}</tbody></table></section>`
    : "";

  return sections || extraSection ? sections + extraSection : `<p class="empty-answer">No submitted answers were stored.</p>`;
}

function isEstimateServiceField(key: string): boolean {
  return /^service_.+_(include|sku|count|usage)$/.test(key);
}

function displayAnswerValue(key: string, answers: Record<string, unknown>): string {
  const value = answers[key];
  const serviceMatch = key.match(/^service_(.+)_(include|sku|count|usage)$/);
  if (serviceMatch) {
    const includeValue = formatValue(answers[`service_${serviceMatch[1]}_include`]).trim();
    if (serviceMatch[2] === "include" && includeValue === "No") {
      return "";
    }
    if (includeValue !== "Yes") {
      return "";
    }
  }
  const otherValue = formatValue(answers[`${key}_other`]).trim();
  if (Array.isArray(value)) {
    const values = value.map((item) => String(item));
    return values.includes("Other") && otherValue ? values.map((item) => (item === "Other" ? `Other: ${otherValue}` : item)).join(", ") : values.join(", ");
  }
  const formatted = formatValue(value).trim();
  if (formatted === "Other" && otherValue) {
    return `Other: ${otherValue}`;
  }
  return formatted;
}

function answerArray(value: unknown): string[] {
  if (Array.isArray(value)) {
    return value.map((item) => String(item));
  }
  return typeof value === "string" && value.trim().length > 0
    ? value
        .split(/[,;|]/)
        .map((item) => item.trim())
        .filter(Boolean)
    : [];
}

function answerValueAt(value: unknown, rowIndex: number): string {
  return answerArray(value)[rowIndex]?.trim() ?? "";
}

function answerText(value: unknown): string {
  return typeof value === "string" ? value : "";
}

function titleizeKey(key: string): string {
  return key
    .replace(/_/g, " ")
    .replace(/\b\w/g, (char) => char.toUpperCase())
    .replace(/\bAdo\b/g, "ADO");
}

function normalizeCatalogText(value: string): string {
  return value.toLowerCase().replace(/[^a-z0-9]/g, "");
}

function estimateEnvironmentMultiplier(answers: Record<string, unknown>): number {
  const environments = answerText(answers.environments) || "Prod";
  const normalized = environments.toLowerCase();
  if (normalized.includes("dev") && normalized.includes("test") && normalized.includes("stage") && normalized.includes("prod")) {
    return 4;
  }
  if (normalized.includes("test") && normalized.includes("stage") && normalized.includes("prod")) {
    return 3;
  }
  if (normalized.includes("stage") && normalized.includes("prod")) {
    return 2;
  }
  return Math.max(1, normalized.split(/[,/]/).filter((item) => item.trim().length > 0).length);
}

function renderRequestRows(requests: AzureInfraRequest[]): string {
  return requests
    .map(
      (request) => {
        const nextAction = nextActionFor(request);
        return `
        <tr>
          <td><a href="/requests/${request.id}">${escapeHtml(request.projectName)}</a></td>
          <td>${escapeHtml(request.projectOwner)}</td>
          <td><span class="queue-status queue-status--${escapeHtml(request.status)}">${escapeHtml(formatStatus(request.status))}</span></td>
          <td><a class="next-action-link" href="/requests/${request.id}${escapeHtml(nextAction.anchor)}">${escapeHtml(nextAction.label)}</a><br><small>${escapeHtml(nextAction.description)}</small></td>
          <td>${request.estimate.currency} ${request.estimate.monthlyTotal.toFixed(2)}</td>
          <td>${new Date(request.createdAt).toLocaleString()}</td>
        </tr>`;
      }
    )
    .join("");
}

function renderRoleRequestRows(requests: AzureInfraRequest[], role: PortalRole): string {
  return requests
    .map(
      (request) => {
        const nextAction = roleNextActionFor(request, role);
        const href = role === "admin" ? `/requests/${request.id}` : `/${role}/requests/${request.id}`;
        const managementLink = role === "platform" ? `<br><a class="next-action-link" href="${escapeHtml(href)}#submission-management">Edit/Delete submission</a>` : "";
        return `
        <tr>
          <td><a href="${escapeHtml(href)}">${escapeHtml(request.projectName)}</a></td>
          <td>${escapeHtml(request.projectOwner)}</td>
          <td><span class="queue-status queue-status--${escapeHtml(request.status)}">${escapeHtml(formatStatus(request.status))}</span></td>
          <td><a class="next-action-link" href="${escapeHtml(href + nextAction.anchor)}">${escapeHtml(nextAction.label)}</a>${managementLink}<br><small>${escapeHtml(nextAction.description)}</small></td>
          <td>${request.estimate.currency} ${request.estimate.monthlyTotal.toFixed(2)}</td>
          <td>${new Date(request.createdAt).toLocaleString()}</td>
        </tr>`;
      }
    )
    .join("");
}

function nextActionFor(request: AzureInfraRequest): { label: string; description: string; anchor: string } {
  if (request.status === "estimate_choice") {
    return { label: "Choose estimate path", description: "Requester decides help or self-submit", anchor: "#estimate" };
  }
  if (request.status === "estimate_help_required") {
    return { label: "Platform estimate", description: "Platform team completes estimate for finance", anchor: "#estimate" };
  }
  if (request.status === "estimate_required") {
    return { label: "Complete estimate", description: "Required before finance review", anchor: "#estimate" };
  }
  if (request.status === "pending_finance") {
    return { label: "Finance review", description: "Approve or reject estimated spend", anchor: "" };
  }
  if (request.status === "platform_delivery_estimate" || request.status === "finance_approved") {
    return { label: "Delivery estimate", description: "Platform team sets expected date", anchor: "#platform-delivery" };
  }
  if (request.status === "waiting_cyber_approval") {
    return { label: "Cyber approval", description: "Expected delivery date is visible", anchor: "#platform-delivery" };
  }
  if (request.status === "firewall_request") {
    return { label: "Firewall request", description: "Complete firewall/private access work", anchor: "#platform-delivery" };
  }
  if (request.status === "ado_setup") {
    return { label: "ADO setup", description: "Required because ADO was selected", anchor: "#platform-delivery" };
  }
  if (request.status === "monitoring_setup") {
    return { label: "Monitoring setup", description: "Complete monitoring before delivery", anchor: "#platform-delivery" };
  }
  if (request.status === "delivered") {
    return { label: "Delivered", description: "Request delivery is complete", anchor: "" };
  }
  return { label: "Closed", description: "Finance rejected this request", anchor: "" };
}

function roleNextActionFor(request: AzureInfraRequest, role: PortalRole): { label: string; description: string; anchor: string } {
  if (role === "admin") {
    return nextActionFor(request);
  }

  if (role === "requester") {
    if (request.status === "withdrawn") {
      return { label: "Withdrawn", description: "This request was withdrawn and is closed", anchor: "" };
    }
    if (request.status === "estimate_choice") {
      return { label: "Choose estimate path", description: "Select help or self-submit", anchor: "#estimate" };
    }
    if (request.status === "estimate_required") {
      return { label: "Submit estimate", description: "Complete the requester estimate", anchor: "#estimate" };
    }
    if (request.status === "estimate_help_required") {
      return { label: "Waiting for platform", description: "Platform is preparing the estimate", anchor: "" };
    }
    if (request.status === "pending_finance") {
      return { label: "Waiting for finance", description: "Estimate is under finance review", anchor: "" };
    }
    if (["platform_delivery_estimate", "finance_approved", "waiting_cyber_approval", "firewall_request", "ado_setup", "monitoring_setup"].includes(request.status)) {
      return { label: "Track delivery", description: "Platform delivery is in progress", anchor: "" };
    }
    if (request.status === "delivered") {
      return { label: "Delivered", description: "Request delivery is complete", anchor: "" };
    }
    return { label: "Closed", description: "Finance rejected this request", anchor: "" };
  }

  if (role === "platform") {
    if (request.status === "withdrawn") {
      return { label: "Withdrawn", description: "This request was withdrawn and is closed", anchor: "" };
    }
    if (request.status === "estimate_help_required") {
      return { label: "Complete estimate", description: "Submit estimate for finance", anchor: "#estimate" };
    }
    if (request.status === "platform_delivery_estimate" || request.status === "finance_approved") {
      return { label: "Set delivery date", description: "Add platform delivery estimate", anchor: "#platform-delivery" };
    }
    if (request.status === "waiting_cyber_approval") {
      return { label: "Cyber approval", description: "Complete cyber approval", anchor: "#platform-delivery" };
    }
    if (request.status === "firewall_request") {
      return { label: "Firewall request", description: "Complete firewall work", anchor: "#platform-delivery" };
    }
    if (request.status === "ado_setup") {
      return { label: "ADO setup", description: "Complete Azure DevOps setup", anchor: "#platform-delivery" };
    }
    if (request.status === "monitoring_setup") {
      return { label: "Monitoring setup", description: "Complete monitoring and deliver", anchor: "#platform-delivery" };
    }
    if (request.status === "delivered") {
      return { label: "Delivered", description: "Request delivery is complete", anchor: "" };
    }
    return { label: "No platform action", description: "Waiting for requester or finance", anchor: "" };
  }

  if (request.status === "pending_finance") {
    return { label: "Review spend", description: "Approve or reject estimate", anchor: "" };
  }
  if (request.status === "withdrawn") {
    return { label: "Withdrawn", description: "This request was withdrawn and is closed", anchor: "" };
  }
  if (request.status === "finance_rejected") {
    return { label: "Rejected", description: "Finance decision recorded", anchor: "" };
  }
  return { label: "Approved", description: "Finance decision recorded", anchor: "" };
}

function formatStatus(status: AzureInfraRequest["status"]): string {
  return status.replace(/_/g, " ");
}

function renderWorkflowStepper(request: AzureInfraRequest): string {
  const steps = [
    { title: "Request submitted", detail: "Intake captured" },
    { title: "Estimate path", detail: "Help or self-submit" },
    { title: "Cost estimate", detail: "Calculator completed" },
    { title: "Finance approval", detail: "Spend is reviewed" },
    { title: "Platform delivery", detail: "Estimate and date set" },
    { title: "Cyber/firewall", detail: "Security dependencies cleared" },
    { title: "ADO/monitoring", detail: "Operational setup complete" },
    { title: "Delivered", detail: "Request closed out" }
  ];
  const currentIndex = workflowStepIndex(request.status);
  return `<section class="workflow-stepper" aria-label="Request workflow">
    ${steps
      .map((step, index) => {
        const stateClass = index < currentIndex ? "is-done" : index === currentIndex ? "is-current" : "";
        const statusText = index < currentIndex ? "Done" : index === currentIndex ? "Current" : "Next";
        return `<article class="workflow-step ${stateClass}"><span>${statusText}</span><strong>${escapeHtml(step.title)}</strong><small>${escapeHtml(step.detail)}</small></article>`;
      })
      .join("")}
  </section>`;
}

function workflowStepIndex(status: AzureInfraRequest["status"]): number {
  if (status === "estimate_choice") return 1;
  if (status === "estimate_required" || status === "estimate_help_required") return 2;
  if (status === "withdrawn") return 0;
  if (status === "pending_finance" || status === "finance_rejected") return 3;
  if (status === "platform_delivery_estimate" || status === "finance_approved") return 4;
  if (status === "waiting_cyber_approval" || status === "firewall_request") return 5;
  if (status === "ado_setup" || status === "monitoring_setup") return 6;
  if (status === "delivered") return 7;
  return 0;
}

function formatValue(value: unknown): string {
  if (Array.isArray(value)) {
    return value.map((item) => String(item)).join(", ");
  }
  if (value && typeof value === "object") {
    return JSON.stringify(value);
  }
  return value === undefined || value === null ? "" : String(value);
}

function escapeHtml(value: string): string {
  return value.replace(/[&<>"]/g, (char) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[char] ?? char);
}
