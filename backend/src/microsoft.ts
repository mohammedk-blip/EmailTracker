import { type User, getUser, publicUser, newSession } from "./auth";
import { DAY_MS, EMAIL_RE, HOUR_MS, json, randomHex, readJson, type Env } from "./util";

/**
 * Sign in with Microsoft.
 *
 * The add-in or dashboard gets an ID token from Microsoft for this tracker's app registration
 * (MS_CLIENT_ID) and posts it to /auth/microsoft. The token is verified here (signature, audience,
 * issuer, expiry), the person's sign-in name is checked against ALLOWED_DOMAINS, and the tracker
 * hands back its own session token, which is used exactly like an API key afterwards. Nothing from
 * Microsoft is stored except the tenant id, object id and sign-in name.
 */

const JWKS_URL = "https://login.microsoftonline.com/common/discovery/v2.0/keys";
/** Tenant id Microsoft uses for personal (outlook.com) accounts; these are never accepted. */
const CONSUMER_TENANT = "9188040d-6c67-4c5b-b112-36a304b66dad";
const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const SKEW_S = 300;

interface Jwk extends JsonWebKey {
  kid?: string;
}
let jwksCache: { at: number; keys: Jwk[] } | null = null;
// (lastForcedRefresh is declared below, next to the other limits.)

/** Test hook: forget cached Microsoft signing keys. */
export function resetJwksCache(): void {
  jwksCache = null;
  lastForcedRefresh = 0;
}

async function signingKeys(force = false): Promise<Jwk[]> {
  const now = Date.now();
  if (!force && jwksCache && now - jwksCache.at < 6 * HOUR_MS) return jwksCache.keys;
  const res = await fetch(JWKS_URL);
  if (!res.ok) throw new Error(`jwks ${res.status}`);
  const body = (await res.json()) as { keys?: Jwk[] };
  jwksCache = { at: now, keys: Array.isArray(body.keys) ? body.keys : [] };
  return jwksCache.keys;
}

function b64uToBytes(s: string): Uint8Array {
  const b = atob(s.replace(/-/g, "+").replace(/_/g, "/") + "===".slice((s.length + 3) % 4));
  const out = new Uint8Array(b.length);
  for (let i = 0; i < b.length; i++) out[i] = b.charCodeAt(i);
  return out;
}
const b64uToJson = <T>(s: string): T => JSON.parse(new TextDecoder().decode(b64uToBytes(s))) as T;

export interface MicrosoftIdentity {
  tid: string;
  oid: string;
  /** Sign-in name (UPN), lower case. Its domain is one the organisation has proved it owns. */
  email: string;
  name: string;
}

export const allowedDomains = (env: Env): string[] =>
  (env.ALLOWED_DOMAINS ?? "")
    .split(",")
    .map((d) => d.trim().toLowerCase().replace(/^@/, ""))
    .filter(Boolean);

const allowedTenants = (env: Env): string[] =>
  (env.MS_ALLOWED_TENANTS ?? "")
    .split(",")
    .map((d) => d.trim().toLowerCase())
    .filter(Boolean);

export const microsoftEnabled = (env: Env): boolean => GUID_RE.test(env.MS_CLIENT_ID ?? "") && allowedDomains(env).length > 0;

/** Reasons a token is refused that are safe to show; anything else is reported as "invalid_token". */
const KNOWN_REASONS = new Set([
  "malformed_token", "unsupported_token", "unknown_signing_key", "bad_signature", "wrong_audience", "missing_claims", "wrong_issuer",
  "token_expired", "token_not_yet_valid", "token_too_old", "not_an_id_token", "personal_account", "tenant_not_allowed", "no_sign_in_name",
]);
/** An ID token must be fresh: this limits how long a captured one could be replayed. */
const MAX_TOKEN_AGE_S = 600;
let lastForcedRefresh = 0;

/** Verifies a Microsoft ID token. Throws an Error whose message is a short machine-readable reason. */
export async function verifyMicrosoftIdToken(env: Env, token: string, nowMs = Date.now()): Promise<MicrosoftIdentity> {
  const parts = token.split(".");
  if (parts.length !== 3) throw new Error("malformed_token");
  let header: { alg?: string; kid?: string };
  let c: Record<string, unknown>;
  try {
    header = b64uToJson(parts[0]);
    c = b64uToJson(parts[1]);
  } catch {
    throw new Error("malformed_token");
  }
  if (header.alg !== "RS256" || !header.kid) throw new Error("unsupported_token");

  let jwk = (await signingKeys()).find((k) => k.kid === header.kid);
  if (!jwk && Date.now() - lastForcedRefresh > 5 * 60_000) {
    // Microsoft rotated its keys. At most one forced refresh every five minutes, so a stream of
    // made-up key ids can't make the tracker hammer Microsoft.
    lastForcedRefresh = Date.now();
    jwk = (await signingKeys(true)).find((k) => k.kid === header.kid);
  }
  if (!jwk) throw new Error("unknown_signing_key");
  const key = await crypto.subtle.importKey("jwk", { kty: jwk.kty, n: jwk.n, e: jwk.e, alg: "RS256", ext: true }, { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" }, false, ["verify"]);
  const ok = await crypto.subtle.verify("RSASSA-PKCS1-v1_5", key, b64uToBytes(parts[2]), new TextEncoder().encode(`${parts[0]}.${parts[1]}`));
  if (!ok) throw new Error("bad_signature");

  const now = Math.floor(nowMs / 1000);
  const tid = typeof c.tid === "string" ? c.tid.toLowerCase() : "";
  const oid = typeof c.oid === "string" ? c.oid.toLowerCase() : "";
  if (c.aud !== env.MS_CLIENT_ID) throw new Error("wrong_audience");
  if (!GUID_RE.test(tid) || !GUID_RE.test(oid)) throw new Error("missing_claims");
  if (c.iss !== `https://login.microsoftonline.com/${tid}/v2.0`) throw new Error("wrong_issuer");
  if (typeof c.exp !== "number" || c.exp + SKEW_S < now) throw new Error("token_expired");
  if (typeof c.nbf === "number" && c.nbf - SKEW_S > now) throw new Error("token_not_yet_valid");
  if (typeof c.iat !== "number" || now - c.iat > MAX_TOKEN_AGE_S + SKEW_S) throw new Error("token_too_old");
  // Access tokens for an API of this app would share the audience: only sign-in tokens are accepted.
  if (c.scp !== undefined || c.roles !== undefined) throw new Error("not_an_id_token");
  if (tid === CONSUMER_TENANT) throw new Error("personal_account");
  const tenants = allowedTenants(env);
  if (tenants.length && !tenants.includes(tid)) throw new Error("tenant_not_allowed");
  // The sign-in name, not the `email` claim: an organisation can only use domains it has verified
  // in sign-in names, while `email` can be set freely by whoever runs the organisation.
  const email = typeof c.preferred_username === "string" ? c.preferred_username.trim().toLowerCase() : "";
  if (!EMAIL_RE.test(email) || email.includes("#")) throw new Error("no_sign_in_name");
  return { tid, oid, email, name: typeof c.name === "string" ? c.name.trim().slice(0, 120) : "" };
}

function domainAllowed(env: Env, email: string): boolean {
  const domain = email.split("@")[1] ?? "";
  return allowedDomains(env).includes(domain);
}

/** GET /auth/config (public): tells the add-in whether to show "Sign in with Microsoft". */
export function handleAuthConfig(env: Env): Response {
  return json({ microsoft: microsoftEnabled(env) ? { clientId: env.MS_CLIENT_ID } : null });
}

/**
 * POST /auth/microsoft { idToken, label? }
 * - Called with a valid key or session: links this Microsoft account to that tracker account.
 * - Otherwise: signs in the linked account, or creates a member account if the domain is allowed.
 */
export async function handleMicrosoftSignIn(req: Request, env: Env, current: User | null, now = Date.now()): Promise<Response> {
  if (req.method !== "POST") return json({ error: "method_not_allowed" }, 405);
  if (!microsoftEnabled(env)) return json({ error: "microsoft_sign_in_not_set_up" }, 404);
  const body = await readJson<{ idToken?: unknown; label?: unknown }>(req);
  if (!body || typeof body.idToken !== "string" || body.idToken.length > 8000) return json({ error: "invalid_request" }, 400);

  let who: MicrosoftIdentity;
  try {
    who = await verifyMicrosoftIdToken(env, body.idToken, now);
  } catch (e) {
    const reason = e instanceof Error ? e.message : "invalid_token";
    if (/^jwks /.test(reason)) return json({ error: "microsoft_unreachable" }, 503);
    return json({ error: "invalid_token", reason: KNOWN_REASONS.has(reason) ? reason : "invalid_token" }, 401);
  }
  if (!domainAllowed(env, who.email)) {
    return json({ error: "domain_not_allowed", detail: `${who.email.split("@")[1]} is not on this tracker's list of allowed domains.` }, 403);
  }

  const identityId = `ms:${who.tid}:${who.oid}`;
  const linked = await env.DB.prepare("SELECT user_id FROM identities WHERE id = ?1").bind(identityId).first<{ user_id: string }>();
  let user: User | null = null;
  let created = false;

  if (linked) {
    user = await getUser(env, linked.user_id);
    if (!user) await env.DB.prepare("DELETE FROM identities WHERE id = ?1").bind(identityId).run(); // account was removed
    else if (current && current.id !== user.id) {
      return json({ error: "linked_to_another_account", detail: "This Microsoft account already belongs to a different tracker account." }, 409);
    }
  }
  if (!user) {
    if (current) user = current;
    else {
      // Someone an admin added by email before they first signed in. Only the admin-set invite
      // address counts, never the `email` field, which people can edit themselves.
      const invited = await env.DB.prepare("SELECT id FROM users WHERE lower(invite_email) = ?1 LIMIT 1").bind(who.email).first<{ id: string }>();
      if (invited) {
        user = await getUser(env, invited.id);
        await env.DB.prepare("UPDATE users SET invite_email = NULL WHERE id = ?1").bind(invited.id).run();
      }
    }
    if (!user) {
      const id = `u_${randomHex(8)}`;
      await env.DB.prepare("INSERT INTO users (id, name, email, role, created_at) VALUES (?1, ?2, ?3, 'member', ?4)")
        .bind(id, who.name || who.email, who.email, now)
        .run();
      user = await getUser(env, id);
      created = true;
    }
    if (!user) return json({ error: "internal_error" }, 500);
    await env.DB.prepare("INSERT OR REPLACE INTO identities (id, user_id, email, created_at) VALUES (?1, ?2, ?3, ?4)")
      .bind(identityId, user.id, who.email, now)
      .run();
    if (!user.email) {
      await env.DB.prepare("UPDATE users SET email = ?1 WHERE id = ?2 AND email IS NULL").bind(who.email, user.id).run();
      user = { ...user, email: who.email };
    }
  }

  const label = typeof body.label === "string" ? body.label.trim().slice(0, 80) : "";
  const token = await newSession(env, user.id, label || who.email, now);
  return json({ token, created, user: publicUser(user), signedInAs: who.email }, created ? 201 : 200);
}

export { DAY_MS };
