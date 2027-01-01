import crypto from "node:crypto";
import { existsSync } from "node:fs";
import path from "node:path";
import express, { type NextFunction, type Request, type RequestHandler, type Response } from "express";
import multer from "multer";
import { createAuthenticatedSession, hasRole, primaryRole, requireAnyRole, requireAuth, requireRole, sessionMiddleware, signOut, type AuthRole } from "./auth.js";
import { parseAzureCalculatorEstimate } from "./azureCalculatorImport.js";
import { textAnswer } from "./answers.js";
import { config } from "./config.js";
import { estimateFromAnswers, estimateServiceCatalog, getServiceSkus, getVmInstances } from "./estimator.js";
import { Mailer } from "./mailer.js";
import { renderFinanceView, renderPlatformView, renderRequest, renderRequesterView, renderRequestList, renderSignInPage, renderSsoHome } from "./portal.js";
import { RequestStore } from "./store.js";
import type { AzureInfraRequest } from "./types.js";

type RawBodyRequest = Request & { rawBody?: string };

const app = express();
app.disable("x-powered-by");
app.set("trust proxy", 1);
const appBaseUrl = new URL(config.APP_BASE_URL);
const store = new RequestStore(
  config.DATA_DIR,
  config.REQUEST_STORAGE_BACKEND === "azure"
    ? {
        backend: "azure",
        storageAccountName: config.AZURE_STORAGE_ACCOUNT_NAME!,
        blobContainerName: config.AZURE_STORAGE_BLOB_CONTAINER,
        tableName: config.AZURE_STORAGE_TABLE_NAME
      }
    : { backend: "file" }
);
const mailer = new Mailer();
const estimateUpload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 8 * 1024 * 1024 } });
const msalBrowserAssetPath = [
  path.join(process.cwd(), "node_modules", "@azure", "msal-browser", "lib", "msal-browser.min.js"),
  path.join(process.cwd(), "..", "..", "node_modules", "@azure", "msal-browser", "lib", "msal-browser.min.js")
].find((candidate) => existsSync(candidate));

app.use((_req, res, next) => {
  res.locals.cspNonce = crypto.randomBytes(16).toString("base64url");
  next();
});
app.use(securityHeaders);

app.use((req, res, next) => {
  if (!config.CANONICAL_HOST_REDIRECT || req.path === "/health") {
    next();
    return;
  }

  const target = new URL(req.originalUrl, appBaseUrl);
  res.redirect(308, target.toString());
});

app.use(
  express.json({
    verify: (req: RawBodyRequest, _res, buffer) => {
      req.rawBody = buffer.toString("utf8");
    }
  })
);
app.use(express.urlencoded({ extended: false }));
app.use(sessionMiddleware());

app.get("/health", (_req, res) => {
  res.json({ ok: true });
});

app.get("/assets/msal-browser.min.js", (_req, res) => {
  if (!msalBrowserAssetPath) {
    res.status(404).type("text/plain").send("MSAL Browser asset is not installed");
    return;
  }
  res.type("application/javascript").sendFile(msalBrowserAssetPath);
});

app.get("/login", (req, res) => {
  res.type("html").send(renderSignInPage(signInPageOptions(req.query.returnTo), responseCspNonce(res)));
});

app.get("/auth/callback", (req, res) => {
  res.type("html").send(renderSignInPage({ ...signInPageOptions(req.query.returnTo), autoComplete: true }, responseCspNonce(res)));
});

app.post("/auth/session", createAuthenticatedSession);
app.get("/logout", signOut);

app.get("/", requireAuth, asyncHandler(async (req, res) => {
  res.redirect(`/${primaryRole(req)}`);
}));

app.get("/workspaces", requireAuth, asyncHandler(async (req, res) => {
  const user = req.session.user ?? { name: "Local user", username: "local", roles: ["requester", "platform", "finance"] as AuthRole[], appRoles: [], groups: [] };
  res.type("html").send(renderSsoHome(user, responseCspNonce(res)));
}));

app.get("/requester", requireRole("requester"), asyncHandler(async (req, res) => {
  res.type("html").send(renderRequesterView(requestsVisibleToRequester(req, await store.all()), getCsrfToken(req), responseCspNonce(res)));
}));

app.get("/platform", requireRole("platform"), asyncHandler(async (_req, res) => {
  res.type("html").send(renderPlatformView(await store.all(), responseCspNonce(res)));
}));

app.get("/finance", requireRole("finance"), asyncHandler(async (_req, res) => {
  res.type("html").send(renderFinanceView(await store.all(), responseCspNonce(res)));
}));

app.post("/estimate", requireAnyRole("requester", "platform"), requireCsrf, asyncHandler(async (req, res) => {
  const estimate = await estimateFromAnswers(req.body as Record<string, unknown>);
  res.json(estimate);
}));

app.get("/requests", requireAuth, asyncHandler(async (req, res) => {
  res.type("html").send(renderRequestList(requestsVisibleToUser(req, await store.all()), responseCspNonce(res)));
}));

app.post("/requests", requireRole("requester"), requireCsrf, async (req, res) => {
  try {
    const answers = { ...(req.body as Record<string, unknown>), submission_source: "portal" };
    validatePortalSubmission(answers);
    const request = await buildRequest(answers);
    request.requesterName = req.session.user?.name;
    request.requesterEmail = req.session.user?.username;
    await store.save(request);
    await sendPlatformNewRequest(request);
    await sendRequesterSubmissionConfirmation(request);
    await sendFinanceApprovalIfReady(request);
    res.redirect(`/requester/requests/${request.id}`);
  } catch (error) {
    console.error(error);
    res.status(400).send(error instanceof Error ? error.message : "Request could not be submitted");
  }
});

app.get("/requests/:id", requireAuth, asyncHandler(async (req, res) => {
  const request = await store.get(req.params.id);
  if (!request) {
    res.status(404).send("Request not found");
    return;
  }
  if (!canReadRequest(req, request, primaryRole(req))) {
    denyRequestAccess(res);
    return;
  }
  res.type("html").send(renderRequest(request, primaryRole(req), getCsrfToken(req), responseCspNonce(res)));
}));

app.get("/:role(requester|platform|finance)/requests/:id", requireAuth, asyncHandler(async (req, res) => {
  const role = req.params.role as "requester" | "platform" | "finance";
  if (config.AUTH_ENABLED && !req.session.user?.roles.includes(role)) {
    res.status(403).send(`Access denied. Your account is not in the ${role} portal group.`);
    return;
  }

  const request = await store.get(req.params.id);
  if (!request) {
    res.status(404).send("Request not found");
    return;
  }
  if (!canReadRequest(req, request, role)) {
    denyRequestAccess(res);
    return;
  }
  res.type("html").send(renderRequest(request, role, getCsrfToken(req), responseCspNonce(res)));
}));

app.post("/requests/:id/submission", requireAnyRole("requester", "platform"), requireCsrf, asyncHandler(async (req, res) => {
  const request = await store.get(req.params.id);
  if (!request) {
    res.status(404).send("Request not found");
    return;
  }
  if (!canEditSubmission(req, request)) {
    denyRequestAccess(res);
    return;
  }

  updateSubmissionDetails(request, req.body as Record<string, unknown>);
  await store.save(request);
  res.redirect(roleRedirectPath(request.id, req.body.returnRole || primaryRole(req), "#submission-management"));
}));

app.post("/requests/:id/withdraw", requireAnyRole("requester", "platform"), requireCsrf, asyncHandler(async (req, res) => {
  const request = await store.get(req.params.id);
  if (!request) {
    res.status(404).send("Request not found");
    return;
  }
  if (!canWithdrawSubmission(req, request)) {
    denyRequestAccess(res);
    return;
  }
  if (req.body.withdrawConfirm !== "withdraw") {
    res.status(400).send("Tick the withdraw confirmation before withdrawing this request.");
    return;
  }

  const withdrawnAt = new Date().toISOString();
  request.answers = {
    ...request.answers,
    submission_withdrawn_at: withdrawnAt,
    submission_withdrawn_by: req.session.user?.username ?? req.session.user?.name ?? "portal"
  };
  request.status = "withdrawn";
  request.updatedAt = withdrawnAt;
  await store.save(request);
  res.redirect(roleRedirectPath(request.id, req.body.returnRole || primaryRole(req), "#submission-management"));
}));

app.post("/requests/:id/delete", requireAnyRole("requester", "platform"), requireCsrf, asyncHandler(async (req, res) => {
  const request = await store.get(req.params.id);
  if (!request) {
    res.status(404).send("Request not found");
    return;
  }
  if (!canDeleteSubmission(req, request)) {
    denyRequestAccess(res);
    return;
  }
  if (req.body.deleteConfirm !== "delete") {
    res.status(400).send("Tick the delete confirmation before deleting this submission.");
    return;
  }

  const deleted = await store.delete(request.id);
  if (!deleted) {
    res.status(404).send("Request not found");
    return;
  }
  res.redirect(roleHomeRedirectPath(req.body.returnRole || primaryRole(req)));
}));

app.post("/requests/:id/estimate", requireAnyRole("requester", "platform"), requireCsrf, async (req, res) => {
  try {
    const request = await store.get(req.params.id);
    if (!request) {
      res.status(404).send("Request not found");
      return;
    }
    if (!canUpdateEstimate(req, request)) {
      denyRequestAccess(res);
      return;
    }
    if (!estimateEditableStatuses.has(request.status)) {
      denyStatusChange(res);
      return;
    }

    const submitAction = req.body.estimateAction === "save" ? "save" : "submit";
    const estimateAnswers = normalizeEstimateAnswers(req.body as Record<string, unknown>);
    validateEstimateSubmission(estimateAnswers);
    const previousStatus = request.status;
    request.answers = { ...request.answers, ...estimateAnswers, require_azure_resource: "Yes" };
    request.estimate = await estimateFromAnswers(request.answers);
    if (submitAction === "submit") {
      request.status = "pending_finance";
    }
    request.updatedAt = new Date().toISOString();
    await store.save(request);
    if (submitAction === "submit" && previousStatus !== "pending_finance") {
      await sendFinanceApprovalIfReady(request);
      await sendRequesterStatusUpdate(request, "Your estimate was submitted to Finance for approval.");
    }
    const redirectRole = req.body.returnRole || primaryRole(req);
    res.redirect(submitAction === "save" ? roleRedirectPath(request.id, redirectRole, "#estimate") : roleStatusRedirectPath(request.id, redirectRole));
  } catch (error) {
    console.error(error);
    res.status(400).send(error instanceof Error ? error.message : "Estimate could not be updated");
  }
});

app.post("/requests/:id/estimate-import", requireAnyRole("requester", "platform"), estimateUpload.single("estimateFile"), requireCsrf, async (req, res) => {
  try {
    const request = await store.get(req.params.id);
    if (!request) {
      res.status(404).send("Request not found");
      return;
    }
    if (!canUpdateEstimate(req, request)) {
      denyRequestAccess(res);
      return;
    }
    if (!estimateEditableStatuses.has(request.status)) {
      denyStatusChange(res);
      return;
    }
    if (!req.file) {
      res.status(400).send("Choose an Azure Pricing Calculator CSV or Excel export to upload.");
      return;
    }

    const importedEstimate = await parseAzureCalculatorEstimate(req.file.buffer, req.file.originalname);
    const importedAt = new Date().toISOString();
    request.answers = {
      ...request.answers,
      require_azure_resource: "Yes",
      azure_calculator_import_file: req.file.originalname,
      azure_calculator_imported_at: importedAt,
      azure_resource_services: importedEstimate.lines.map((line) => line.service)
    };
    request.estimate = importedEstimate;
    request.updatedAt = importedAt;
    await store.save(request);
    res.redirect(roleRedirectPath(request.id, req.body.returnRole || primaryRole(req), "#estimate"));
  } catch (error) {
    console.error(error);
    res.status(400).send(error instanceof Error ? error.message : "Azure Calculator estimate could not be imported");
  }
});

app.post("/requests/:id/estimate-submit", requireAnyRole("requester", "platform"), requireCsrf, async (req, res) => {
  try {
    const request = await store.get(req.params.id);
    if (!request) {
      res.status(404).send("Request not found");
      return;
    }
    if (!canUpdateEstimate(req, request)) {
      denyRequestAccess(res);
      return;
    }
    if (!estimateEditableStatuses.has(request.status)) {
      denyStatusChange(res);
      return;
    }
    if (request.estimate.lines.length === 0) {
      res.status(400).send("Import an Azure Pricing Calculator estimate before submitting to finance.");
      return;
    }

    const previousStatus = request.status;
    request.status = "pending_finance";
    request.updatedAt = new Date().toISOString();
    await store.save(request);
    if (previousStatus !== "pending_finance") {
      await sendFinanceApprovalIfReady(request);
      await sendRequesterStatusUpdate(request, "Your Azure Pricing Calculator estimate was submitted to Finance for approval.");
    }
    res.redirect(roleStatusRedirectPath(request.id, req.body.returnRole || primaryRole(req)));
  } catch (error) {
    console.error(error);
    res.status(400).send(error instanceof Error ? error.message : "Estimate could not be submitted");
  }
});

app.post("/requests/:id/estimate-choice", requireRole("requester"), requireCsrf, asyncHandler(async (req, res) => {
  const request = await store.get(req.params.id);
  if (!request) {
    res.status(404).send("Request not found");
    return;
  }
  if (!isRequesterOwner(req, request)) {
    denyRequestAccess(res);
    return;
  }
  if (!estimateEditableStatuses.has(request.status)) {
    denyStatusChange(res);
    return;
  }

  const choice = req.body.choice === "help" ? "help" : "self";
  const needsPlatformHelp = choice === "help";
  request.status = needsPlatformHelp ? "estimate_help_required" : "estimate_required";
  request.answers = {
    ...request.answers,
    estimate_submission_mode: needsPlatformHelp ? "Need help with cost estimate" : "Submit estimate myself"
  };
  if (needsPlatformHelp) {
    request.platformDelivery = {
      ...request.platformDelivery,
      updatedAt: new Date().toISOString(),
      notes: "Requester asked the platform team to complete the cost estimate before finance review."
    };
  }
  request.updatedAt = new Date().toISOString();
  await store.save(request);
  if (needsPlatformHelp) {
    await sendPlatformEstimateHelp(request);
  }
  await sendRequesterStatusUpdate(
    request,
    needsPlatformHelp ? "The platform team has been asked to complete the Azure estimate." : "You can now upload and submit the Azure Pricing Calculator estimate."
  );
  res.redirect(`/requester/requests/${request.id}${needsPlatformHelp ? "" : "#estimate"}`);
}));

app.post("/requests/:id/finance-decision", requireRole("finance"), requireCsrf, asyncHandler(async (req, res) => {
  const request = await store.get(req.params.id);
  if (!request) {
    res.status(404).send("Request not found");
    return;
  }

  if (request.status !== "pending_finance") {
    denyStatusChange(res);
    return;
  }
  if (config.AUTH_ENABLED && isRequesterOwner(req, request)) {
    res.status(403).type("text/plain").send("Access denied. You cannot record the finance decision on your own request.");
    return;
  }

  const decision = req.body.decision === "approved" ? "approved" : "rejected";
  request.status = decision === "approved" ? "platform_delivery_estimate" : "finance_rejected";
  request.updatedAt = new Date().toISOString();
  request.financeDecision = {
    decision,
    decidedAt: request.updatedAt,
    decidedBy: signedInActor(req),
    comment: optionalString(req.body.comment)
  };
  await store.save(request);

  if (decision === "approved") {
    await mailer.sendPlatformHandoff(request);
  }
  await sendRequesterFinanceDecision(request);

  res.redirect(roleRedirectPath(request.id, req.body.returnRole, decision === "approved" ? "#platform-delivery" : ""));
}));

app.post("/requests/:id/platform-update", requireRole("platform"), requireCsrf, asyncHandler(async (req, res) => {
  const request = await store.get(req.params.id);
  if (!request) {
    res.status(404).send("Request not found");
    return;
  }

  if (req.body.returnRole === "finance") {
    res.redirect(roleRedirectPath(request.id, req.body.returnRole));
    return;
  }

  const now = new Date().toISOString();
  const stage = String(req.body.stage ?? "");
  const allowedStatuses = platformStageStatuses.get(stage);
  if (!allowedStatuses) {
    res.status(400).send("Unknown platform update stage");
    return;
  }
  if (!allowedStatuses.includes(request.status)) {
    denyStatusChange(res);
    return;
  }

  request.platformDelivery = {
    ...request.platformDelivery,
    updatedAt: now,
    updatedBy: signedInActor(req),
    notes: optionalString(req.body.notes) || request.platformDelivery?.notes
  };

  if (stage === "delivery-estimate") {
    request.platformDelivery.deliveryEstimate = optionalString(req.body.deliveryEstimate);
    request.platformDelivery.expectedDeliveryDate = optionalString(req.body.expectedDeliveryDate);
    request.platformDelivery.cyberApprovalStatus = "waiting";
    request.status = "waiting_cyber_approval";
  } else if (stage === "cyber-approval") {
    request.platformDelivery.cyberApprovalStatus = "approved";
    request.platformDelivery.firewallRequestStatus = needsFirewallRequest(request) ? "requested" : "not_required";
    request.status = nextPlatformStatusAfter(request, "cyber");
  } else if (stage === "firewall-request") {
    request.platformDelivery.firewallRequestStatus = "completed";
    request.status = nextPlatformStatusAfter(request, "firewall");
  } else if (stage === "ado-setup") {
    request.platformDelivery.adoStatus = "setup_completed";
    request.status = nextPlatformStatusAfter(request, "ado");
  } else if (stage === "monitoring-setup") {
    request.platformDelivery.monitoringStatus = "completed";
    request.platformDelivery.deliveredAt = now;
    request.status = "delivered";
  } else {
    res.status(400).send("Unknown platform update stage");
    return;
  }

  request.updatedAt = now;
  await store.save(request);
  if (request.status === "delivered") {
    await sendRequesterDeliveryComplete(request);
  } else {
    await sendRequesterStatusUpdate(request, platformStatusMessage(stage));
  }
  res.redirect(roleRedirectPath(request.id, req.body.returnRole, "#platform-delivery"));
}));

// ── Pricing API routes (no auth required – data is public) ──────────────────

const skuCache = new Map<string, { expires: number; data: unknown }>();
const VM_CACHE_TTL = 60 * 60 * 1000;

app.get("/api/service-skus", async (req, res) => {
  const serviceKey = typeof req.query.serviceKey === "string" ? req.query.serviceKey : "";
  const region = typeof req.query.region === "string" ? req.query.region : config.DEFAULT_AZURE_REGION;
  const cacheKey = `skus:${serviceKey}:${region}`;
  const cached = skuCache.get(cacheKey);
  if (cached && cached.expires > Date.now()) {
    res.json(cached.data);
    return;
  }
  try {
    const options = await getServiceSkus(serviceKey, region);
    skuCache.set(cacheKey, { expires: Date.now() + VM_CACHE_TTL, data: options });
    res.json(options);
  } catch (error) {
    console.error("service-skus error", error);
    res.status(500).json([]);
  }
});

app.get("/api/vm-instances", async (req, res) => {
  const region = typeof req.query.region === "string" ? req.query.region : config.DEFAULT_AZURE_REGION;
  const os = typeof req.query.os === "string" ? req.query.os : "linux";
  const cacheKey = `vm:${region}:${os}`;
  const cached = skuCache.get(cacheKey);
  if (cached && cached.expires > Date.now()) {
    res.json(cached.data);
    return;
  }
  try {
    const instances = await getVmInstances(region, os);
    skuCache.set(cacheKey, { expires: Date.now() + VM_CACHE_TTL, data: instances });
    res.json(instances);
  } catch (error) {
    console.error("vm-instances error", error);
    res.status(500).json([]);
  }
});

app.use((error: unknown, _req: Request, res: Response, next: NextFunction) => {
  console.error(error);
  if (res.headersSent) {
    next(error);
    return;
  }
  res.status(500).type("text/plain").send("The portal could not load its data. Please try again shortly.");
});

app.listen(config.PORT, () => {
  console.log(`Azure request approval API listening on ${config.APP_BASE_URL}`);
});

function asyncHandler(handler: (req: Request, res: Response, next: NextFunction) => Promise<void>): RequestHandler {
  return (req, res, next) => {
    void handler(req, res, next).catch(next);
  };
}

function securityHeaders(_req: Request, res: Response, next: NextFunction): void {
  res.setHeader("Content-Security-Policy", contentSecurityPolicy(responseCspNonce(res)));
  res.setHeader("X-Content-Type-Options", "nosniff");
  res.setHeader("X-Frame-Options", "DENY");
  res.setHeader("Referrer-Policy", "strict-origin-when-cross-origin");
  res.setHeader("Permissions-Policy", "camera=(), microphone=(), geolocation=(), payment=(), usb=()");
  res.setHeader("Cross-Origin-Opener-Policy", "same-origin");
  res.setHeader("Cross-Origin-Resource-Policy", "same-origin");
  res.setHeader("Origin-Agent-Cluster", "?1");
  res.setHeader("X-Permitted-Cross-Domain-Policies", "none");
  if (config.APP_BASE_URL.startsWith("https://")) {
    res.setHeader("Strict-Transport-Security", "max-age=15552000");
  }
  next();
}

function contentSecurityPolicy(cspNonce: string): string {
  return [
    "default-src 'self'",
    "base-uri 'self'",
    "object-src 'none'",
    "frame-ancestors 'none'",
    "frame-src https://login.microsoftonline.com https://*.msauth.net https://*.msftauth.net",
    "img-src 'self' data:",
    "font-src 'self' data:",
    `script-src 'self' 'nonce-${cspNonce}'`,
    "script-src-attr 'none'",
    `style-src 'self' 'nonce-${cspNonce}'`,
    "style-src-attr 'none'",
    "connect-src 'self' https://login.microsoftonline.com https://*.msauth.net https://*.msftauth.net",
    "form-action 'self'"
  ].join("; ");
}

function responseCspNonce(res: Response): string {
  return typeof res.locals.cspNonce === "string" ? res.locals.cspNonce : "";
}

function getCsrfToken(req: Request): string {
  if (!req.session.csrfToken) {
    req.session.csrfToken = crypto.randomBytes(32).toString("base64url");
  }
  return req.session.csrfToken;
}

function requireCsrf(req: Request, res: Response, next: NextFunction): void {
  if (!config.AUTH_ENABLED) {
    next();
    return;
  }

  const expected = req.session.csrfToken;
  const received = csrfTokenFromRequest(req);
  if (expected && received && safeTokenEquals(expected, received)) {
    next();
    return;
  }

  res.status(403).type("text/plain").send("Invalid or missing CSRF token.");
}

function csrfTokenFromRequest(req: Request): string {
  if (typeof req.body?._csrf === "string") {
    return req.body._csrf;
  }
  const headerToken = req.headers["x-csrf-token"];
  return typeof headerToken === "string" ? headerToken : "";
}

function safeTokenEquals(expected: string, received: string): boolean {
  const expectedBuffer = Buffer.from(expected);
  const receivedBuffer = Buffer.from(received);
  return expectedBuffer.length === receivedBuffer.length && crypto.timingSafeEqual(expectedBuffer, receivedBuffer);
}

function signInPageOptions(returnTo: unknown) {
  return {
    clientId: config.ENTRA_CLIENT_ID,
    tenantId: config.ENTRA_TENANT_ID,
    redirectUri: config.ENTRA_REDIRECT_URI,
    returnTo: typeof returnTo === "string" && returnTo.startsWith("/") && !returnTo.startsWith("//") ? returnTo : "/"
  };
}

function requestsVisibleToUser(req: Request, requests: AzureInfraRequest[]): AzureInfraRequest[] {
  if (!config.AUTH_ENABLED || hasRole(req, "platform") || hasRole(req, "finance")) {
    return requests;
  }
  return requestsVisibleToRequester(req, requests);
}

function requestsVisibleToRequester(req: Request, requests: AzureInfraRequest[]): AzureInfraRequest[] {
  return requests.filter((request) => isRequesterOwner(req, request));
}

function canReadRequest(req: Request, request: AzureInfraRequest, role: "requester" | "platform" | "finance"): boolean {
  if (!config.AUTH_ENABLED) {
    return true;
  }
  if (role === "requester") {
    return isRequesterOwner(req, request);
  }
  return hasRole(req, role);
}

function canUpdateEstimate(req: Request, request: AzureInfraRequest): boolean {
  if (!config.AUTH_ENABLED) {
    return true;
  }
  return hasRole(req, "platform") || isRequesterOwner(req, request);
}

// The estimate is locked once it goes to finance, so the approved amount is the reviewed amount.
const estimateEditableStatuses = new Set<AzureInfraRequest["status"]>([
  "estimate_choice",
  "estimate_required",
  "estimate_help_required"
]);

// Each platform stage can only be completed from the status that precedes it.
const platformStageStatuses = new Map<string, AzureInfraRequest["status"][]>([
  ["delivery-estimate", ["platform_delivery_estimate", "finance_approved"]],
  ["cyber-approval", ["waiting_cyber_approval"]],
  ["firewall-request", ["firewall_request"]],
  ["ado-setup", ["ado_setup"]],
  ["monitoring-setup", ["monitoring_setup"]]
]);

function signedInActor(req: Request): string {
  return req.session.user?.username ?? "local";
}

function denyStatusChange(res: Response): void {
  res.status(409).type("text/plain").send("This action is not available at the request's current stage.");
}

const requesterManageableStatuses = new Set<AzureInfraRequest["status"]>([
  "estimate_choice",
  "estimate_required",
  "estimate_help_required",
  "pending_finance",
  "finance_rejected"
]);

function canEditSubmission(req: Request, request: AzureInfraRequest): boolean {
  if (!config.AUTH_ENABLED) {
    return true;
  }
  return hasRole(req, "platform") || (isRequesterOwner(req, request) && requesterManageableStatuses.has(request.status));
}

function canDeleteSubmission(req: Request, request: AzureInfraRequest): boolean {
  return canEditSubmission(req, request);
}

function canWithdrawSubmission(req: Request, request: AzureInfraRequest): boolean {
  if (request.status === "withdrawn" || request.status === "delivered") {
    return false;
  }
  return canEditSubmission(req, request);
}

function isRequesterOwner(req: Request, request: AzureInfraRequest): boolean {
  if (!config.AUTH_ENABLED) {
    return true;
  }
  const signedInUser = req.session.user?.username?.trim().toLowerCase();
  const requesterEmail = request.requesterEmail?.trim().toLowerCase();
  return Boolean(signedInUser && requesterEmail && signedInUser === requesterEmail);
}

function denyRequestAccess(res: Response): void {
  res.status(403).type("text/plain").send("Access denied. You are not allowed to open or update this request.");
}

async function buildRequest(answers: Record<string, unknown>): Promise<AzureInfraRequest> {
  const now = new Date().toISOString();
  const estimate = await estimateFromAnswers(answers);
  const requiresAzureResource = textAnswer(answers, "require_azure_resource", "No").toLowerCase() === "yes";
  return {
    id: crypto.randomUUID(),
    createdAt: now,
    updatedAt: now,
    status: requiresAzureResource ? "estimate_choice" : "pending_finance",
    projectName: textAnswer(answers, "project_name", "Untitled Azure Request"),
    projectOwner: textAnswer(answers, "project_owner_developer_name", "Unknown"),
    department: textAnswer(answers, "department", "Unknown"),
    costCentreCode: textAnswer(answers, "cost_centre_code", "Unknown"),
    urgency: textAnswer(answers, "urgency"),
    answers,
    estimate
  };
}

function nextPlatformStatusAfter(request: AzureInfraRequest, completedStage: "cyber" | "firewall" | "ado"): AzureInfraRequest["status"] {
  if (completedStage === "cyber" && needsFirewallRequest(request)) {
    return "firewall_request";
  }
  if ((completedStage === "cyber" || completedStage === "firewall") && needsAdoSetup(request)) {
    return "ado_setup";
  }
  if ((completedStage === "cyber" || completedStage === "firewall" || completedStage === "ado") && needsMonitoringSetup(request)) {
    return "monitoring_setup";
  }
  request.platformDelivery = { ...request.platformDelivery, deliveredAt: new Date().toISOString() };
  return "delivered";
}

function roleRedirectPath(requestId: string, returnRole: unknown, anchor = ""): string {
  const role = typeof returnRole === "string" ? returnRole : "";
  if (role === "requester") {
    return `/requester/requests/${requestId}${anchor}`;
  }
  if (role === "platform" || role === "finance") {
    return `/${role}/requests/${requestId}${anchor}`;
  }
  return `/requests/${requestId}${anchor}`;
}

function roleHomeRedirectPath(returnRole: unknown): string {
  const role = typeof returnRole === "string" ? returnRole : "";
  if (role === "requester" || role === "platform" || role === "finance") {
    return `/${role}`;
  }
  return "/requests";
}

function roleStatusRedirectPath(requestId: string, returnRole: unknown): string {
  const path = roleRedirectPath(requestId, returnRole);
  return returnRole === "requester" ? `${path}?view=status` : path;
}

const portalSubmissionKeys = [
  "project_name",
  "project_description",
  "project_owner_developer_name",
  "project_manager_name",
  "urgency",
  "expected_delivery_date",
  "go_live_date",
  "service_principal_app_registration",
  "app_registration_with",
  "app_registration_with_other",
  "require_azure_resource",
  "project_type",
  "project_type_other",
  "existing_project_name",
  "department",
  "cost_centre_code",
  "environments",
  "environments_other",
  "application_criticality",
  "disaster_recovery_required",
  "dr_criticality_notes",
  "network_access",
  "require_domain",
  "domain_names",
  "integration",
  "integration_other",
  "destination_source_ips_ports",
  "platform_monitoring_required",
  "code_deployment",
  "existing_ado_org",
  "ado_project_name",
  "preferred_ado_project_name"
] as const;

function updateSubmissionDetails(request: AzureInfraRequest, body: Record<string, unknown>): void {
  const nextAnswers = { ...request.answers };
  for (const key of portalSubmissionKeys) {
    nextAnswers[key] = cleanSubmittedAnswer(body[key]);
  }
  validatePortalSubmission(nextAnswers);

  request.projectName = textAnswer(nextAnswers, "project_name", request.projectName);
  request.projectOwner = textAnswer(nextAnswers, "project_owner_developer_name", request.projectOwner);
  request.department = textAnswer(nextAnswers, "department", "Unknown");
  request.costCentreCode = textAnswer(nextAnswers, "cost_centre_code", "Unknown");
  request.urgency = optionalString(nextAnswers.urgency);
  request.answers = nextAnswers;
  request.updatedAt = new Date().toISOString();
}

function cleanSubmittedAnswer(value: unknown): string | string[] {
  if (Array.isArray(value)) {
    return value.filter((item): item is string => typeof item === "string").map((item) => item.trim());
  }
  return typeof value === "string" ? value.trim() : "";
}

function needsFirewallRequest(request: AzureInfraRequest): boolean {
  const networkAccess = textAnswer(request.answers, "network_access").toLowerCase();
  return networkAccess.includes("private") || networkAccess.includes("hybrid") || textAnswer(request.answers, "require_domain").toLowerCase() === "yes";
}

function needsAdoSetup(request: AzureInfraRequest): boolean {
  return textAnswer(request.answers, "code_deployment").toLowerCase() === "yes";
}

function needsMonitoringSetup(request: AzureInfraRequest): boolean {
  return textAnswer(request.answers, "platform_monitoring_required").toLowerCase() === "yes";
}

async function sendFinanceApprovalIfReady(request: AzureInfraRequest): Promise<void> {
  if (request.status !== "pending_finance") {
    return;
  }
  try {
    await mailer.sendFinanceApproval(request);
  } catch (error) {
    console.error("Finance approval email failed", error);
  }
}

async function sendPlatformNewRequest(request: AzureInfraRequest): Promise<void> {
  try {
    await mailer.sendPlatformNewRequest(request);
  } catch (error) {
    console.error("Platform new request email failed", error);
  }
}

async function sendRequesterSubmissionConfirmation(request: AzureInfraRequest): Promise<void> {
  try {
    await mailer.sendRequesterSubmissionConfirmation(request);
  } catch (error) {
    console.error("Requester submission email failed", error);
  }
}

async function sendRequesterStatusUpdate(request: AzureInfraRequest, message?: string): Promise<void> {
  try {
    await mailer.sendRequesterStatusUpdate(request, message);
  } catch (error) {
    console.error("Requester status email failed", error);
  }
}

async function sendPlatformEstimateHelp(request: AzureInfraRequest): Promise<void> {
  try {
    await mailer.sendPlatformEstimateHelp(request);
  } catch (error) {
    console.error("Platform estimate help email failed", error);
  }
}

function platformStatusMessage(stage: string): string {
  if (stage === "delivery-estimate") {
    return "The platform team added a delivery estimate and moved the request to cyber approval.";
  }
  if (stage === "cyber-approval") {
    return "Cyber approval was recorded and the platform workflow moved to the next step.";
  }
  if (stage === "firewall-request") {
    return "The firewall request step was completed and the platform workflow moved to the next step.";
  }
  if (stage === "ado-setup") {
    return "Azure DevOps setup was completed and the platform workflow moved to the next step.";
  }
  return "The platform team updated your request.";
}

async function sendRequesterFinanceDecision(request: AzureInfraRequest): Promise<void> {
  try {
    await mailer.sendRequesterFinanceDecision(request);
  } catch (error) {
    console.error("Requester finance decision email failed", error);
  }
}

async function sendRequesterDeliveryComplete(request: AzureInfraRequest): Promise<void> {
  try {
    await mailer.sendRequesterDeliveryComplete(request);
  } catch (error) {
    console.error("Requester delivery email failed", error);
  }
}

function validatePortalSubmission(answers: Record<string, unknown>): void {
  const errors: string[] = [];
  const require = (key: string, label: string) => {
    if (!hasAnswer(answers[key])) {
      errors.push(`${label} is required.`);
    }
  };

  require("project_name", "Project Name");
  require("project_description", "Project Description");
  require("project_owner_developer_name", "Project Owner/ Developer Name");
  require("service_principal_app_registration", "Service principal / App registration");
  require("require_azure_resource", "Require Azure Resource");

  if (textAnswer(answers, "service_principal_app_registration") === "Yes") {
    require("app_registration_with", "App registration with");
  }

  if (textAnswer(answers, "require_azure_resource") === "Yes") {
    require("project_type", "Project Type");
    require("department", "Department");
    require("cost_centre_code", "Cost Centre - Code");
    require("environments", "Environments");
    require("application_criticality", "Application Criticality");
    require("disaster_recovery_required", "Disaster Recovery Required");
    require("network_access", "Network Access");
    require("require_domain", "Require Domain");
    require("integration", "Integration");
    require("platform_monitoring_required", "Platform Monitoring Required");
    require("code_deployment", "Code Deployment");
  }

  if (textAnswer(answers, "code_deployment") === "Yes") {
    require("existing_ado_org", "Do you have existing ADO (Azure DevOps Org)");
  }

  for (const [key, value] of Object.entries(answers)) {
    for (const item of answerValues(value)) {
      if (unsafeAnswerPattern.test(item)) {
        errors.push(`${key} contains script, HTML event, or javascript-like content.`);
      }
    }
  }

  if (errors.length > 0) {
    throw new Error(errors.join(" "));
  }
}

function validateSubmissionDetails(answers: Record<string, unknown>): void {
  const errors: string[] = [];
  const require = (key: string, label: string) => {
    if (!hasAnswer(answers[key])) {
      errors.push(`${label} is required.`);
    }
  };

  require("project_name", "Project Name");
  require("project_description", "Project Description");
  require("project_owner_developer_name", "Project Owner/ Developer Name");
  require("department", "Department");
  require("cost_centre_code", "Cost Centre - Code");

  for (const [key, value] of Object.entries(answers)) {
    for (const item of answerValues(value)) {
      if (unsafeAnswerPattern.test(item)) {
        errors.push(`${key} contains script, HTML event, or javascript-like content.`);
      }
    }
  }

  if (errors.length > 0) {
    throw new Error(errors.join(" "));
  }
}

function hasAnswer(value: unknown): boolean {
  return answerValues(value).some((item) => item.trim().length > 0);
}

function answerValues(value: unknown): string[] {
  if (Array.isArray(value)) {
    return value.flatMap(answerValues);
  }
  return typeof value === "string" ? [value] : [];
}

function answerValueAt(value: unknown, rowIndex: number): string {
  return answerValues(value)[rowIndex]?.trim() ?? "";
}

function collapseValues(values: string[]): string | string[] {
  return values.length === 1 ? values[0] : values;
}

const unsafeAnswerPattern = /<\/?\s*script|javascript:|data:text\/html|onerror\s*=|onload\s*=/i;

function normalizeEstimateAnswers(answers: Record<string, unknown>): Record<string, unknown> {
  const normalized: Record<string, unknown> = {
    azure_region: answers.azure_region,
    compute_sku_or_plan: answers.compute_sku_or_plan,
    database_sku: answers.database_sku,
    resource_quantity_per_environment: answers.resource_quantity_per_environment,
    monthly_runtime_hours: answers.monthly_runtime_hours,
    storage_gb_per_environment: answers.storage_gb_per_environment,
    estimated_outbound_gb_month: answers.estimated_outbound_gb_month
  };

  const hasCalculatorRows = estimateServiceCatalog.some((service) => {
    const includeKey = `service_${service.key}_include`;
    const skuKey = `service_${service.key}_sku`;
    const countKey = `service_${service.key}_count`;
    const usageKey = `service_${service.key}_usage`;
    return hasAnswer(answers[includeKey]) || hasAnswer(answers[skuKey]) || hasAnswer(answers[countKey]) || hasAnswer(answers[usageKey]);
  });
  const legacySelectedServices = new Set(answerValues(answers.azure_resource_services));
  const selectedServices: string[] = [];
  for (const service of estimateServiceCatalog) {
    const includeKey = `service_${service.key}_include`;
    const skuKey = `service_${service.key}_sku`;
    const countKey = `service_${service.key}_count`;
    const usageKey = `service_${service.key}_usage`;
    if (hasCalculatorRows) {
      const rowCount = Math.max(answerValues(answers[includeKey]).length, answerValues(answers[skuKey]).length, answerValues(answers[countKey]).length, answerValues(answers[usageKey]).length);
      const includes: string[] = [];
      const skus: string[] = [];
      const counts: string[] = [];
      const usages: string[] = [];
      for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
        if (answerValueAt(answers[includeKey], rowIndex) !== "Yes") {
          continue;
        }
        includes.push("Yes");
        skus.push(answerValueAt(answers[skuKey], rowIndex) || service.defaultSku);
        counts.push(answerValueAt(answers[countKey], rowIndex) || "1");
        usages.push(answerValueAt(answers[usageKey], rowIndex) || legacyUsageAnswer(answers, service) || String(service.usage.defaultValue));
        selectedServices.push(service.label);
      }
      normalized[includeKey] = collapseValues(includes.length > 0 ? includes : ["No"]);
      normalized[skuKey] = collapseValues(skus.length > 0 ? skus : [service.defaultSku]);
      normalized[countKey] = collapseValues(counts.length > 0 ? counts : ["0"]);
      normalized[usageKey] = collapseValues(usages.length > 0 ? usages : [String(service.usage.defaultValue)]);
    } else {
      const isSelected = legacySelectedServices.has(service.label);
      normalized[includeKey] = isSelected ? "Yes" : "No";
      normalized[skuKey] = isSelected ? textAnswer(answers, skuKey) || service.defaultSku : service.defaultSku;
      normalized[countKey] = isSelected ? textAnswer(answers, countKey) || "1" : "0";
      normalized[usageKey] = isSelected
        ? textAnswer(answers, usageKey) || legacyUsageAnswer(answers, service) || String(service.usage.defaultValue)
        : String(service.usage.defaultValue);
      if (isSelected) {
        selectedServices.push(service.label);
      }
    }
  }

  normalized.azure_resource_services = hasCalculatorRows ? selectedServices : answers.azure_resource_services;
  return normalized;
}

function validateEstimateSubmission(answers: Record<string, unknown>): void {
  const errors: string[] = [];
  if (!hasAnswer(answers.azure_resource_services)) {
    errors.push("Choose at least one Azure service for the estimate.");
  }

  const allowedServiceLabels = new Set(estimateServiceCatalog.map((service) => service.label));
  for (const serviceLabel of answerValues(answers.azure_resource_services)) {
    if (!allowedServiceLabels.has(serviceLabel)) {
      errors.push(`${serviceLabel} is not a supported estimate service.`);
    }
  }

  for (const service of estimateServiceCatalog) {
    const includeKey = `service_${service.key}_include`;
    const skuKey = `service_${service.key}_sku`;
    const countKey = `service_${service.key}_count`;
    const usageKey = `service_${service.key}_usage`;
    const rowCount = Math.max(answerValues(answers[includeKey]).length, answerValues(answers[skuKey]).length, answerValues(answers[countKey]).length, answerValues(answers[usageKey]).length);

    for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
      const includeValue = answerValueAt(answers[includeKey], rowIndex);
      const skuValue = answerValueAt(answers[skuKey], rowIndex);
      const countValue = answerValueAt(answers[countKey], rowIndex);
      const usageValue = answerValueAt(answers[usageKey], rowIndex);

      if (includeValue && includeValue !== "Yes" && includeValue !== "No") {
        errors.push(`${service.label} include must be Yes or No.`);
      }
      if (skuValue && !service.skuOptions.includes(skuValue)) {
        errors.push(`${service.label} SKU must be one of the dropdown options.`);
      }
      if (countValue) {
        const count = Number(countValue);
        if (!Number.isInteger(count) || count < 0 || count > 10) {
          errors.push(`${service.label} count must be a value from 0 to 10.`);
        }
        if (includeValue === "Yes" && count < 1) {
          errors.push(`${service.label} count must be at least 1 when included.`);
        }
      }
      if (usageValue) {
        const usage = Number(usageValue);
        if (!Number.isFinite(usage) || usage < service.usage.min || usage > service.usage.max) {
          errors.push(`${service.label} ${service.usage.label.toLowerCase()} must be between ${service.usage.min} and ${service.usage.max}.`);
        }
      }
    }
  }

  validateNumberRange(answers, errors, "resource_quantity_per_environment", "Quantity per environment", 1, 100);
  validateNumberRange(answers, errors, "monthly_runtime_hours", "Monthly runtime hours", 1, 744);
  validateNumberRange(answers, errors, "storage_gb_per_environment", "Storage GB per environment", 0, 10240);
  validateNumberRange(answers, errors, "estimated_outbound_gb_month", "Outbound GB per month", 0, 10240);

  for (const [key, value] of Object.entries(answers)) {
    for (const item of answerValues(value)) {
      if (unsafeAnswerPattern.test(item)) {
        errors.push(`${key} contains script, HTML event, or javascript-like content.`);
      }
    }
  }

  if (errors.length > 0) {
    throw new Error(errors.join(" "));
  }
}

function legacyUsageAnswer(answers: Record<string, unknown>, service: (typeof estimateServiceCatalog)[number]): string {
  if (service.usage.legacyKey) {
    return textAnswer(answers, service.usage.legacyKey);
  }
  return "";
}

function validateNumberRange(
  answers: Record<string, unknown>,
  errors: string[],
  key: string,
  label: string,
  min: number,
  max: number
): void {
  const value = textAnswer(answers, key);
  if (!value) {
    return;
  }

  const numericValue = Number(value);
  if (!Number.isFinite(numericValue) || numericValue < min || numericValue > max) {
    errors.push(`${label} must be between ${min} and ${max}.`);
  }
}

function optionalString(value: unknown): string | undefined {
  return typeof value === "string" && value.trim().length > 0 ? value.trim() : undefined;
}
