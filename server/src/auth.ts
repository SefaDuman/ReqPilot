// ─────────────────────────────────────────────────────────────────────────────
// Microsoft Entra ID bearer-token validation for the MCP endpoint.
//
// Microsoft 365 Copilot signs the user in (Entra SSO plugin auth) and sends the
// user's access token for this API. Auth is enforced when ENTRA_API_CLIENT_ID is
// set; otherwise the server runs open (local development / sample mode).
// ─────────────────────────────────────────────────────────────────────────────

import 'dotenv/config';
import type { Request, Response, NextFunction } from 'express';
import type { AuthInfo } from '@modelcontextprotocol/sdk/server/auth/types.js';
import { createRemoteJWKSet, jwtVerify } from 'jose';

const tenantId = process.env.ENTRA_TENANT_ID?.trim() || process.env.DATAVERSE_TENANT_ID?.trim() || '';
const apiClientId = process.env.ENTRA_API_CLIENT_ID?.trim() || '';

export const authEnabled = Boolean(tenantId && apiClientId);

const audiences = [
  apiClientId,
  `api://${apiClientId}`,
  ...(process.env.ENTRA_API_AUDIENCES?.split(',').map((a) => a.trim()).filter(Boolean) ?? []),
];
const issuers = [`https://login.microsoftonline.com/${tenantId}/v2.0`, `https://sts.windows.net/${tenantId}/`];
const REQUIRED_SCOPE = 'access_as_user';

const jwks = authEnabled
  ? createRemoteJWKSet(new URL(`https://login.microsoftonline.com/${tenantId}/discovery/v2.0/keys`))
  : null;

export interface SignedInUser {
  oid: string;
  name?: string;
  upn?: string;
}

/** The signed-in user attached to an MCP request, if the request was authenticated. */
export function userFromAuthInfo(authInfo: AuthInfo | undefined): SignedInUser | undefined {
  const extra = authInfo?.extra as Partial<SignedInUser> | undefined;
  return extra?.oid ? { oid: extra.oid, name: extra.name, upn: extra.upn } : undefined;
}

/** Express middleware: validates the bearer token and sets req.auth (read by the MCP transport). */
export async function requireAuth(req: Request, res: Response, next: NextFunction): Promise<void> {
  if (!authEnabled || !jwks) return next();
  if (req.method === 'OPTIONS') return next();

  const header = req.headers.authorization ?? '';
  const token = /^Bearer\s+(.+)$/i.exec(header)?.[1];
  if (!token) {
    res.status(401).set('WWW-Authenticate', 'Bearer').json({ error: 'Sign-in required.' });
    return;
  }

  try {
    const { payload } = await jwtVerify(token, jwks, { audience: audiences, issuer: issuers });
    if (payload.tid !== tenantId) throw new Error('Token is from a different tenant.');
    const scopes = String(payload.scp ?? '').split(' ').filter(Boolean);
    if (!scopes.includes(REQUIRED_SCOPE)) throw new Error(`Token is missing the ${REQUIRED_SCOPE} scope.`);
    const oid = String(payload.oid ?? '');
    if (!oid) throw new Error('Token has no user object id.');

    (req as Request & { auth?: AuthInfo }).auth = {
      token,
      clientId: String(payload.azp ?? payload.appid ?? ''),
      scopes,
      expiresAt: payload.exp,
      extra: {
        oid,
        name: payload.name ? String(payload.name) : undefined,
        upn: String(payload.preferred_username ?? payload.upn ?? '') || undefined,
      },
    };
    next();
  } catch (err) {
    console.warn('Rejected bearer token:', err instanceof Error ? err.message : err);
    res
      .status(401)
      .set('WWW-Authenticate', 'Bearer error="invalid_token"')
      .json({ error: 'Invalid or expired token.' });
  }
}
