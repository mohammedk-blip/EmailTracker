import { OAuthProvider, type AuthRequest } from "@cloudflare/workers-oauth-provider";
import { getUser, type User } from "./auth";
import { handleRpc, MCP_PROTOCOL_VERSIONS, type ApiCall } from "./claude";
import { json, randomHex, readJson, type Env } from "./util";

/**
 * The Claude connector: an MCP endpoint at /mcp, protected by an OAuth handshake.
 *
 *   1. Claude registers itself (/register) and sends the person's browser to /authorize.
 *   2. /authorize checks the request, parks it for ten minutes under an unguessable id and sends
 *      the browser to the approval page on the add-in's site (connect.html).
 *   3. That page shows who is asking and what they would get. When the signed-in person presses
 *      Allow, it calls POST /auth/connector with their tracker session.
 *   4. Only then is Claude given a code, which it swaps at /token for an access token that is bound
 *      to that one tracker user. Tokens and registered clients live in KV; only hashes are stored.
 *
 * The connector is off unless MCP_RESOURCE_URL, CONNECT_PAGE_URL and the OAUTH_KV binding are set.
 */

const PENDING_TTL_S = 600;
const MAX_MCP_BODY = 1_000_000;
const PENDING_PREFIX = "pending:";
const REQ_RE = /^[a-f0-9]{48}$/;

interface Pending {
  request: AuthRequest;
  clientName: string;
  redirectHost: string;
}

/**
 * Where a connected app may send the browser after approval. Registration is open to the
 * internet, so without this anyone could register a look-alike "Claude" that returns to their own
 * server. Only Claude's published callbacks and apps on the person's own computer are accepted.
 */
const CLAUDE_CALLBACKS = new Set(["https://claude.ai/api/mcp/auth_callback", "https://claude.com/api/mcp/auth_callback"]);
export function redirectAllowed(uri: unknown): boolean {
  if (typeof uri !== "string" || uri.length > 300) return false;
  if (CLAUDE_CALLBACKS.has(uri)) return true;
  try {
    const u = new URL(uri);
    return u.protocol === "http:" && (u.hostname === "localhost" || u.hostname === "127.0.0.1") && !u.username && !u.password;
  } catch {
    return false;
  }
}
const isLoopback = (uri: string) => !CLAUDE_CALLBACKS.has(uri);

export const connectorEnabled = (env: Env): boolean => !!env.MCP_RESOURCE_URL && !!env.CONNECT_PAGE_URL && !!env.OAUTH_KV;

type Handler = { fetch(req: Request, env: Env, ctx: ExecutionContext): Promise<Response> };
let cached: { resource: string; provider: OAuthProvider<Env> } | null = null;

/** The OAuth provider wrapping the tracker, or null when the connector is not configured. */
export function connectorProvider(env: Env, mcp: Handler, tracker: Handler): OAuthProvider<Env> | null {
  if (!connectorEnabled(env)) return null;
  const resource = env.MCP_RESOURCE_URL!;
  if (cached?.resource === resource) return cached.provider;
  const provider = new OAuthProvider<Env>({
    apiRoute: new URL(resource).pathname,
    apiHandler: mcp as never,
    defaultHandler: tracker as never,
    authorizeEndpoint: "/authorize",
    tokenEndpoint: "/token",
    clientRegistrationEndpoint: "/register",
    resourceMetadata: { resource, resource_name: "Email Tracker" },
    scopesSupported: ["tracker"],
    accessTokenTTL: 3600,
    // A connector unused for 60 days has to be approved again.
    refreshTokenTTL: 180 * 24 * 3600,
    refreshTokenIdleTTL: 60 * 24 * 3600,
    clientRegistrationCallback: ({ clientMetadata: m }) => {
      const uris = m.redirect_uris;
      if (!Array.isArray(uris) || !uris.length || uris.length > 5 || !uris.every(redirectAllowed)) {
        return { code: "invalid_redirect_uri", description: "Only Claude's callback addresses and apps on this computer can connect." };
      }
      for (const k of ["client_name", "client_uri", "logo_uri", "policy_uri", "tos_uri"]) {
        if (m[k] !== undefined && (typeof m[k] !== "string" || (m[k] as string).length > 300)) return { description: `${k} is too long.` };
      }
      return undefined;
    },
    // The first unauthenticated probe (a 401) is normal; everything else is worth a log line.
    onError: ({ status, code, description }: { status: number; code: string; description: string }) => {
      if (status !== 401) console.warn("connector oauth error", status, code, description);
    },
  });
  cached = { resource, provider };
  return provider;
}

/** GET /authorize: validate, park the request, send the browser to the approval page. */
export async function connectorAuthorize(req: Request, env: Env): Promise<Response> {
  if (!connectorEnabled(env) || !env.OAUTH_PROVIDER) return new Response("Not found", { status: 404 });
  // Checked first, so an error redirect can never go to an address outside the allow-list.
  if (!redirectAllowed(new URL(req.url).searchParams.get("redirect_uri"))) {
    return new Response("This connection request is not from Claude. Start again from Claude.", { status: 400 });
  }
  let request: AuthRequest;
  try {
    request = await env.OAUTH_PROVIDER.parseAuthRequest(req);
  } catch (e) {
    const to = (e as { redirectTo?: string }).redirectTo;
    if (to && redirectAllowed(to.split("?")[0])) return Response.redirect(to, 302);
    return new Response("This connection request is not valid. Start again from Claude.", { status: 400 });
  }
  if (!redirectAllowed(request.redirectUri) || (request.state ?? "").length > 2000) {
    return new Response("This connection request is not valid. Start again from Claude.", { status: 400 });
  }
  const client = await env.OAUTH_PROVIDER.lookupClient(request.clientId);
  if (!client) return new Response("Unknown client. Start again from Claude.", { status: 400 });
  const redirectHost = isLoopback(request.redirectUri) ? "an app on this computer" : new URL(request.redirectUri).host;
  const id = randomHex(24);
  const pending: Pending = { request, clientName: String(client.clientName ?? "An application").slice(0, 80), redirectHost };
  await env.OAUTH_KV!.put(PENDING_PREFIX + id, JSON.stringify(pending), { expirationTtl: PENDING_TTL_S });
  const page = new URL(env.CONNECT_PAGE_URL!);
  page.searchParams.set("req", id);
  return new Response(null, { status: 302, headers: { Location: page.toString(), "Cache-Control": "no-store", "Referrer-Policy": "no-referrer" } });
}

async function loadPending(env: Env, id: unknown): Promise<Pending | null> {
  if (typeof id !== "string" || !REQ_RE.test(id)) return null;
  const raw = await env.OAUTH_KV!.get(PENDING_PREFIX + id);
  if (!raw) return null;
  try {
    return JSON.parse(raw) as Pending;
  } catch {
    return null;
  }
}

/**
 * GET  /auth/connector?req=…           -> who is asking (shown on the approval page; no sign-in needed)
 * POST /auth/connector { req, approve } -> the signed-in person's decision; returns where to send the browser
 */
export async function connectorApproval(req: Request, env: Env, user: User | null): Promise<Response> {
  if (!connectorEnabled(env) || !env.OAUTH_PROVIDER) return json({ error: "connector_not_set_up" }, 404);

  if (req.method === "GET") {
    const p = await loadPending(env, new URL(req.url).searchParams.get("req"));
    return p ? json({ clientName: p.clientName, redirectHost: p.redirectHost }) : json({ error: "not_found" }, 404);
  }
  if (req.method !== "POST") return json({ error: "method_not_allowed" }, 405);
  if (!user) return json({ error: "unauthorized" }, 401);
  const body = await readJson<{ req?: unknown; approve?: unknown }>(req);
  if (!body || typeof body.approve !== "boolean") return json({ error: "invalid_request" }, 400);
  const p = await loadPending(env, body.req);
  if (!p) return json({ error: "not_found" }, 404);
  await env.OAUTH_KV!.delete(PENDING_PREFIX + (body.req as string)); // one decision per request

  if (!body.approve) {
    const back = new URL(p.request.redirectUri);
    back.searchParams.set("error", "access_denied");
    if (p.request.state) back.searchParams.set("state", p.request.state);
    return json({ redirectTo: back.toString() });
  }
  const { redirectTo } = await env.OAUTH_PROVIDER.completeAuthorization({
    request: p.request,
    userId: user.id,
    metadata: { client: p.clientName },
    scope: ["tracker"],
    props: { userId: user.id },
  });
  return json({ redirectTo });
}

export interface Connector {
  id: string;
  /** Name the app gave itself when it connected. */
  client: string;
  createdAt: number;
  expiresAt: number | null;
}

/** Apps this person has connected. */
export async function listConnectors(env: Env, userId: string): Promise<Connector[]> {
  if (!connectorEnabled(env) || !env.OAUTH_PROVIDER) return [];
  const out: Connector[] = [];
  let cursor: string | undefined;
  do {
    const page = await env.OAUTH_PROVIDER.listUserGrants(userId, { cursor, limit: 100 });
    for (const g of page.items) {
      out.push({ id: g.id, client: String((g.metadata as { client?: unknown } | null)?.client ?? "An application").slice(0, 80), createdAt: g.createdAt * 1000, expiresAt: g.expiresAt ? g.expiresAt * 1000 : null });
    }
    cursor = page.cursor;
  } while (cursor && out.length < 500);
  return out;
}

/** Disconnects one app. False when it is not this person's. */
export async function revokeConnector(env: Env, userId: string, grantId: string): Promise<boolean> {
  if (!(await listConnectors(env, userId)).some((c) => c.id === grantId)) return false;
  await env.OAUTH_PROVIDER!.revokeGrant(grantId, userId);
  return true;
}

export async function revokeAllConnectors(env: Env, userId: string): Promise<void> {
  try {
    for (const c of await listConnectors(env, userId)) await env.OAUTH_PROVIDER!.revokeGrant(c.id, userId);
  } catch (e) {
    console.error("revoking connectors failed", e);
  }
}

/** Browsers send Origin; Claude's servers and Claude Code do not. Only known Claude pages and local tools may call from a browser. */
function originAllowed(origin: string | null): boolean {
  if (!origin) return true;
  try {
    const u = new URL(origin);
    return u.origin === "https://claude.ai" || u.origin === "https://claude.com" || u.hostname === "localhost" || u.hostname === "127.0.0.1";
  } catch {
    return false;
  }
}

/** The /mcp endpoint. Reached only with a valid access token; `ctx.props.userId` says whose. */
export function makeMcpHandler(apiFor: (env: Env, ctx: ExecutionContext, user: User, origin: string) => ApiCall): Handler {
  return {
    async fetch(req, env, ctx) {
      if (!originAllowed(req.headers.get("Origin"))) return json({ error: "origin_not_allowed" }, 403);
      if (req.method !== "POST") return new Response(null, { status: 405, headers: { Allow: "POST" } });
      const version = req.headers.get("MCP-Protocol-Version");
      if (version && !MCP_PROTOCOL_VERSIONS.includes(version)) {
        return json({ jsonrpc: "2.0", id: null, error: { code: -32600, message: `Unsupported MCP-Protocol-Version. Supported: ${MCP_PROTOCOL_VERSIONS.join(", ")}` } }, 400);
      }
      const userId = (ctx as unknown as { props?: { userId?: string } }).props?.userId;
      const user = userId ? await getUser(env, userId) : null;
      // The person was removed from the tracker after connecting: make Claude sign in again.
      if (!user) return json({ error: "invalid_token", error_description: "This Email Tracker account no longer exists." }, 401, { "WWW-Authenticate": 'Bearer realm="OAuth", error="invalid_token"' });

      if (Number(req.headers.get("Content-Length") ?? 0) > MAX_MCP_BODY) return json({ jsonrpc: "2.0", id: null, error: { code: -32600, message: "Request too large" } }, 413);
      const msg = await readJson<unknown>(req);
      if (msg === null) return json({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "Parse error" } }, 400);
      const origin = new URL(req.url).origin;
      const api = apiFor(env, ctx, user, origin);
      if (Array.isArray(msg)) {
        if (msg.length > 20) return json({ jsonrpc: "2.0", id: null, error: { code: -32600, message: "Too many messages in one batch" } }, 400);
        const out: object[] = [];
        for (const m of msg) {
          const r = await handleRpc(env, user, origin, api, m); // one at a time, so limits can't be raced
          if (r) out.push(r);
        }
        return out.length ? json(out) : new Response(null, { status: 202 });
      }
      const out = await handleRpc(env, user, origin, api, msg);
      return out ? json(out) : new Response(null, { status: 202 });
    },
  };
}
