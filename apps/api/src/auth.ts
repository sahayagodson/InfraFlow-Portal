import session from "express-session";
import type { NextFunction, Request, RequestHandler, Response } from "express";
import { createRemoteJWKSet, jwtVerify } from "jose";
import { config } from "./config.js";
import { createAzureTableSessionStore } from "./sessionStore.js";

export type AuthRole = "requester" | "platform" | "finance";

export type AuthenticatedUser = {
  name: string;
  username: string;
  roles: AuthRole[];
  appRoles: string[];
  groups: string[];
};

declare module "express-session" {
  interface SessionData {
    user?: AuthenticatedUser;
    csrfToken?: string;
  }
}

const roleGroups: Partial<Record<AuthRole, string>> = {
  requester: config.AAD_REQUESTER_GROUP_ID?.toLowerCase(),
  platform: config.AAD_PLATFORM_GROUP_ID?.toLowerCase(),
  finance: config.AAD_FINANCE_GROUP_ID?.toLowerCase()
};

const issuer = `https://login.microsoftonline.com/${config.ENTRA_TENANT_ID}/v2.0`;
const jwks = createRemoteJWKSet(new URL(`https://login.microsoftonline.com/${config.ENTRA_TENANT_ID}/discovery/v2.0/keys`));

export function sessionMiddleware(): RequestHandler {
  const store = config.REQUEST_STORAGE_BACKEND === "azure"
    ? createAzureTableSessionStore({
        storageAccountName: config.AZURE_STORAGE_ACCOUNT_NAME!,
        tableName: config.AZURE_STORAGE_TABLE_NAME
      })
    : undefined;

  return session({
    name: "azure_infra_request.sid",
    store,
    secret: config.SESSION_SECRET,
    resave: false,
    saveUninitialized: false,
    cookie: {
      httpOnly: true,
      sameSite: "lax",
      secure: config.APP_BASE_URL.startsWith("https://"),
      maxAge: 8 * 60 * 60 * 1000
    }
  });
}

export async function createAuthenticatedSession(req: Request, res: Response): Promise<void> {
  const idToken = typeof req.body?.idToken === "string" ? req.body.idToken : "";
  if (!idToken) {
    res.status(400).json({ error: "Missing Entra ID token." });
    return;
  }

  try {
    const { payload } = await jwtVerify(idToken, jwks, {
      issuer,
      audience: config.ENTRA_CLIENT_ID
    });

    const groups = stringArrayClaim(payload.groups);
    const appRoles = stringArrayClaim(payload.roles);
    const roles = rolesForClaims(appRoles, groups);
    if (roles.length === 0) {
      res.status(403).json({ error: "You signed in, but you are not assigned to a portal app role." });
      return;
    }

    req.session.user = {
      name: claimText(payload.name) || claimText(payload.preferred_username) || "Signed-in user",
      username: claimText(payload.preferred_username) || claimText(payload.email) || claimText(payload.sub) || "unknown",
      roles,
      appRoles,
      groups
    };
    req.session.save((error) => {
      if (error) {
        console.error("Portal session save failed", error);
        res.status(500).json({ error: "The portal session could not be saved." });
        return;
      }

      res.json({ ok: true, user: req.session.user });
    });
  } catch (error) {
    console.error("Entra token validation failed", error);
    res.status(401).json({ error: "The Entra sign-in token could not be validated." });
  }
}

export function signOut(req: Request, res: Response): void {
  req.session.destroy(() => {
    res.clearCookie("azure_infra_request.sid");
    res.redirect("/login");
  });
}

export function requireAuth(req: Request, res: Response, next: NextFunction): void {
  if (!config.AUTH_ENABLED || req.session.user) {
    next();
    return;
  }

  res.redirect(`/login?returnTo=${encodeURIComponent(req.originalUrl)}`);
}

export function requireRole(role: AuthRole): RequestHandler {
  return (req, res, next) => {
    if (!config.AUTH_ENABLED) {
      next();
      return;
    }
    if (!req.session.user) {
      res.redirect(`/login?returnTo=${encodeURIComponent(req.originalUrl)}`);
      return;
    }
    if (!hasRole(req, role)) {
      res.status(403).type("html").send(`Access denied. Your account is not assigned to the ${role} portal role.`);
      return;
    }
    next();
  };
}

export function requireAnyRole(...roles: AuthRole[]): RequestHandler {
  return (req, res, next) => {
    if (!config.AUTH_ENABLED) {
      next();
      return;
    }
    if (!req.session.user) {
      res.redirect(`/login?returnTo=${encodeURIComponent(req.originalUrl)}`);
      return;
    }
    if (!roles.some((role) => hasRole(req, role))) {
      res.status(403).type("html").send("Access denied. Your account is not assigned to this portal action.");
      return;
    }
    next();
  };
}

export function hasRole(req: Request, role: AuthRole): boolean {
  return req.session.user?.roles.includes(role) ?? false;
}

export function primaryRole(req: Request): AuthRole {
  return req.session.user?.roles[0] ?? "requester";
}

function rolesForGroups(groups: string[]): AuthRole[] {
  const normalizedGroups = new Set(groups.map((group) => group.toLowerCase()));
  return (Object.keys(roleGroups) as AuthRole[]).filter((role) => {
    const groupId = roleGroups[role];
    return groupId ? normalizedGroups.has(groupId) : false;
  });
}

function rolesForClaims(appRoles: string[], groups: string[]): AuthRole[] {
  const normalizedAppRoles = new Set(appRoles.map((role) => role.toLowerCase()));
  const mappedAppRoles = (Object.keys(roleGroups) as AuthRole[]).filter((role) => normalizedAppRoles.has(role));
  const mappedGroupRoles = rolesForGroups(groups);
  return [...new Set([...mappedAppRoles, ...mappedGroupRoles])];
}

function stringArrayClaim(value: unknown): string[] {
  return Array.isArray(value) ? value.filter((item): item is string => typeof item === "string") : [];
}

function claimText(value: unknown): string {
  return typeof value === "string" ? value : "";
}