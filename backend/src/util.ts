import type { RequestFingerprint } from "./classify";

export interface Env {
  DB: D1Database;
  /** Secret. API key of the built-in "owner" (admin) account. */
  API_KEY: string;
  /** Secret. HMAC key that signs tracked links so /l/ can't be used as an open redirect. */
  LINK_SIGNING_SECRET: string;
  /** Comma-separated list of origins allowed to call the API (the add-in's host). "*" allows any. */
  ALLOWED_ORIGINS?: string;
  RETENTION_DAYS?: string;
  AUTOMATED_WINDOW_SECONDS?: string;
  /** "ip_or_ua" (default), "ip" or "off". How opens from the sender's own devices are detected. */
  SENDER_MATCH?: string;
  SENDER_FINGERPRINT_DAYS?: string;
  /**
   * Optional custom tracking domain(s) for pixel and link URLs, as JSON mapping the
   * sender's email domain to an origin, with "*" as the default, e.g.
   * {"granadafunds.com":"https://t.granadafunds.com","*":"https://t.elgwailykamal.com"}.
   * Each origin must be a custom domain / route of this Worker.
   */
  TRACKING_ORIGINS?: string;
  /** Application (client) ID of this tracker's Microsoft Entra app registration. Unset = no Microsoft sign-in. */
  MS_CLIENT_ID?: string;
  /** Comma-separated email domains whose people may sign in with Microsoft, e.g. "firm.com,fund.com". */
  ALLOWED_DOMAINS?: string;
  /** Optional comma-separated Microsoft tenant ids; when set, only these organisations may sign in. */
  MS_ALLOWED_TENANTS?: string;
  /** Claude connector: the exact URL people paste into Claude, e.g. "https://tracker.example.com/mcp". Unset = connector off. */
  MCP_RESOURCE_URL?: string;
  /** Claude connector: the approval page on the add-in's site, e.g. "https://addin.example.com/connect.html". */
  CONNECT_PAGE_URL?: string;
  /** Claude connector: token and client storage for the sign-in handshake. */
  OAUTH_KV?: KVNamespace;
  /** Injected by the connector's OAuth provider. */
  OAUTH_PROVIDER?: import("@cloudflare/workers-oauth-provider").OAuthHelpers;
}

export const DAY_MS = 86_400_000;
/** Opens and clicks kept per email (each kind). Further hits are answered but not stored. */
export const MAX_EVENTS_PER_MESSAGE = 500;
export const HOUR_MS = 3_600_000;
export const ID_RE = /^[A-Za-z0-9_-]{16,64}$/;
export const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

export function num(v: string | null | undefined, fallback: number): number {
  if (v === null || v === undefined || v === "") return fallback;
  const n = Number(v);
  return Number.isFinite(n) && n >= 0 ? n : fallback;
}

export function corsHeaders(req: Request, env: Env): Record<string, string> {
  const origin = req.headers.get("Origin");
  const allowed = (env.ALLOWED_ORIGINS ?? "").split(",").map((s) => s.trim()).filter(Boolean);
  if (!origin) return {};
  if (allowed.includes("*") || allowed.includes(origin)) {
    return {
      "Access-Control-Allow-Origin": origin,
      "Access-Control-Allow-Methods": "GET, POST, PUT, PATCH, DELETE, OPTIONS",
      "Access-Control-Allow-Headers": "Authorization, Content-Type",
      "Access-Control-Max-Age": "86400",
      Vary: "Origin",
    };
  }
  return { Vary: "Origin" };
}

export function json(data: unknown, status = 200, extra: Record<string, string> = {}): Response {
  return new Response(JSON.stringify(data), {
    status,
    headers: { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store", ...extra },
  });
}

export async function readJson<T>(req: Request): Promise<T | null> {
  try {
    return (await req.json()) as T;
  } catch {
    return null;
  }
}

export function timingSafeEqual(a: string, b: string): boolean {
  const enc = new TextEncoder();
  const ab = enc.encode(a);
  const bb = enc.encode(b);
  let diff = ab.length ^ bb.length;
  for (let i = 0; i < Math.max(ab.length, bb.length); i++) diff |= (ab[i] ?? 0) ^ (bb[i] ?? 0);
  return diff === 0;
}

const hex = (buf: ArrayBuffer) => [...new Uint8Array(buf)].map((b) => b.toString(16).padStart(2, "0")).join("");

export async function sha256Hex(s: string): Promise<string> {
  return hex(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(s)));
}

export async function hmacHex(secret: string, data: string): Promise<string> {
  const key = await crypto.subtle.importKey("raw", new TextEncoder().encode(secret), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
  return hex(await crypto.subtle.sign("HMAC", key, new TextEncoder().encode(data))).slice(0, 32);
}

export function randomHex(bytes: number): string {
  const b = new Uint8Array(bytes);
  crypto.getRandomValues(b);
  return [...b].map((x) => x.toString(16).padStart(2, "0")).join("");
}

export function isHttpUrl(u: string): boolean {
  try {
    const p = new URL(u);
    return p.protocol === "http:" || p.protocol === "https:";
  } catch {
    return false;
  }
}

export function fingerprint(req: Request): RequestFingerprint {
  const cf = (req as unknown as { cf?: IncomingRequestCfProperties }).cf;
  return {
    ip: req.headers.get("CF-Connecting-IP"),
    userAgent: req.headers.get("User-Agent") ?? "",
    asn: typeof cf?.asn === "number" ? cf.asn : null,
    asOrg: typeof cf?.asOrganization === "string" ? cf.asOrganization : null,
  };
}

export function country(req: Request): string | null {
  const cf = (req as unknown as { cf?: IncomingRequestCfProperties }).cf;
  return (cf?.country as string | undefined) ?? null;
}

/** Origin to use in pixel/link URLs for a sender (custom tracking domain if configured). */
export function trackingOrigin(env: Env, requestOrigin: string, sender?: string | null): string {
  const map = parseOrigins(env);
  const domain = (sender ?? "").split("@")[1]?.toLowerCase();
  // Own properties only: a sender at "constructor" must not pick up Object.prototype members.
  return (domain && Object.prototype.hasOwnProperty.call(map, domain) && map[domain]) || map["*"] || requestOrigin;
}

/** Every origin this deployment may have used in pixel URLs (so clients can recognise their own pixels). */
export function allTrackingOrigins(env: Env, requestOrigin: string): string[] {
  return [...new Set([requestOrigin, ...Object.values(parseOrigins(env))])];
}

function parseOrigins(env: Env): Record<string, string> {
  if (!env.TRACKING_ORIGINS) return {};
  try {
    const raw = JSON.parse(env.TRACKING_ORIGINS) as Record<string, unknown>;
    const out: Record<string, string> = {};
    for (const [k, v] of Object.entries(raw)) {
      const origin = typeof v === "string" ? v.trim().replace(/\/+$/, "") : "";
      if (/^https:\/\/[A-Za-z0-9.-]+$/.test(origin)) out[k.trim().toLowerCase()] = origin;
      else console.error(`TRACKING_ORIGINS: ignored the address for "${k}": it must look like https://link.example.com`);
    }
    return out;
  } catch {
    console.error("TRACKING_ORIGINS is not valid JSON: every email uses the default address");
    return {};
  }
}
