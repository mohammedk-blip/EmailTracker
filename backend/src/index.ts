import { classify, type RequestFingerprint } from "./classify";

export interface Env {
  DB: D1Database;
  /** Secret. Bearer token required on the /messages API. */
  API_KEY: string;
  /** Secret. HMAC key that signs tracked links so /l/ can't be used as an open redirect. */
  LINK_SIGNING_SECRET: string;
  /** Comma-separated list of origins allowed to call the API (the add-in's host). "*" allows any. */
  ALLOWED_ORIGINS?: string;
  RETENTION_DAYS?: string;
  AUTOMATED_WINDOW_SECONDS?: string;
  /** "ip_or_ua" (default), "ip" or "off". How opens from the sender's own devices are detected. */
  SENDER_MATCH?: string;
  /** How long a sender IP/UA fingerprint stays valid, in days. */
  SENDER_FINGERPRINT_DAYS?: string;
}

const DAY_MS = 86_400_000;
const ID_RE = /^[A-Za-z0-9_-]{16,64}$/;
const MAX_RECIPIENTS = 500;
const MAX_LINKS = 200;

// 42-byte transparent 1x1 GIF.
const GIF_BYTES = Uint8Array.from(
  atob("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7"),
  (c) => c.charCodeAt(0),
);

const NO_CACHE = {
  "Cache-Control": "no-store, no-cache, must-revalidate, private, max-age=0",
  Pragma: "no-cache",
  Expires: "0",
};

// ---------------------------------------------------------------- helpers

function num(v: string | undefined, fallback: number): number {
  const n = Number(v);
  return Number.isFinite(n) && n >= 0 ? n : fallback;
}

function corsHeaders(req: Request, env: Env): Record<string, string> {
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

function json(data: unknown, status = 200, extra: Record<string, string> = {}): Response {
  return new Response(JSON.stringify(data), {
    status,
    headers: { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store", ...extra },
  });
}

function timingSafeEqual(a: string, b: string): boolean {
  const enc = new TextEncoder();
  const ab = enc.encode(a);
  const bb = enc.encode(b);
  // Compare full length every time; length mismatch still fails.
  let diff = ab.length ^ bb.length;
  for (let i = 0; i < Math.max(ab.length, bb.length); i++) diff |= (ab[i] ?? 0) ^ (bb[i] ?? 0);
  return diff === 0;
}

function isAuthorized(req: Request, env: Env): boolean {
  if (!env.API_KEY) return false;
  const h = req.headers.get("Authorization") ?? "";
  const m = /^Bearer\s+(.+)$/i.exec(h);
  return !!m && timingSafeEqual(m[1].trim(), env.API_KEY);
}

function fingerprint(req: Request): RequestFingerprint {
  const cf = (req as unknown as { cf?: IncomingRequestCfProperties }).cf;
  return {
    ip: req.headers.get("CF-Connecting-IP"),
    userAgent: req.headers.get("User-Agent") ?? "",
    asn: typeof cf?.asn === "number" ? cf.asn : null,
    asOrg: typeof cf?.asOrganization === "string" ? cf.asOrganization : null,
  };
}

function country(req: Request): string | null {
  const cf = (req as unknown as { cf?: IncomingRequestCfProperties }).cf;
  return (cf?.country as string | undefined) ?? null;
}

async function hmacHex(secret: string, data: string): Promise<string> {
  const key = await crypto.subtle.importKey(
    "raw",
    new TextEncoder().encode(secret),
    { name: "HMAC", hash: "SHA-256" },
    false,
    ["sign"],
  );
  const sig = await crypto.subtle.sign("HMAC", key, new TextEncoder().encode(data));
  return [...new Uint8Array(sig)].map((b) => b.toString(16).padStart(2, "0")).join("").slice(0, 32);
}

function isHttpUrl(u: string): boolean {
  try {
    const p = new URL(u);
    return p.protocol === "http:" || p.protocol === "https:";
  } catch {
    return false;
  }
}

/** Remember the IP/UA of an authenticated caller: these are the sender's own devices. */
async function recordSenderFingerprint(env: Env, req: Request, now: number): Promise<void> {
  const fp = fingerprint(req);
  if (!fp.ip) return;
  await env.DB.prepare(
    `INSERT INTO sender_fingerprints (ip, user_agent, last_seen) VALUES (?1, ?2, ?3)
     ON CONFLICT (ip, user_agent) DO UPDATE SET last_seen = excluded.last_seen`,
  )
    .bind(fp.ip, fp.userAgent, now)
    .run();
}

async function isFromSender(env: Env, fp: RequestFingerprint, now: number): Promise<boolean> {
  const mode = (env.SENDER_MATCH ?? "ip_or_ua").toLowerCase();
  if (mode === "off") return false;
  const since = now - num(env.SENDER_FINGERPRINT_DAYS, 30) * DAY_MS;
  if (mode === "ip") {
    if (!fp.ip) return false;
    const r = await env.DB.prepare(
      "SELECT 1 FROM sender_fingerprints WHERE ip = ?1 AND last_seen >= ?2 LIMIT 1",
    ).bind(fp.ip, since).first();
    return !!r;
  }
  const r = await env.DB.prepare(
    `SELECT 1 FROM sender_fingerprints
     WHERE last_seen >= ?3 AND (ip = ?1 OR (?2 <> '' AND user_agent = ?2)) LIMIT 1`,
  ).bind(fp.ip ?? "", fp.userAgent, since).first();
  return !!r;
}

async function trackedLinksFor(env: Env, origin: string, id: string, links: string[]) {
  const out: Record<string, string> = {};
  for (const link of links) {
    if (!isHttpUrl(link)) continue;
    const s = await hmacHex(env.LINK_SIGNING_SECRET, `${id}\n${link}`);
    out[link] = `${origin}/l/${id}?u=${encodeURIComponent(link)}&s=${s}`;
  }
  return out;
}

// ---------------------------------------------------------------- handlers

interface RegisterBody {
  id?: string;
  subject?: string;
  recipients?: string[];
  sender?: string;
  sentAt?: number | string;
  source?: string;
  links?: string[];
}

function parseSentAt(v: unknown, now: number): number | null {
  if (v === undefined || v === null || v === "") return now;
  const t = typeof v === "number" ? v : Date.parse(String(v));
  if (!Number.isFinite(t)) return null;
  // Reject clocks that are wildly off; fall back to server time if slightly in the future.
  if (Math.abs(t - now) > 7 * DAY_MS) return null;
  return Math.min(t, now);
}

function cleanRecipients(v: unknown): string[] | null {
  if (v === undefined) return [];
  if (!Array.isArray(v) || v.length > MAX_RECIPIENTS) return null;
  return v.filter((x): x is string => typeof x === "string").map((s) => s.trim().slice(0, 320)).filter(Boolean);
}

async function registerMessage(req: Request, env: Env, url: URL, now: number): Promise<Response> {
  let body: RegisterBody;
  try {
    body = (await req.json()) as RegisterBody;
  } catch {
    return json({ error: "invalid_json" }, 400);
  }
  const id = body.id ?? crypto.randomUUID().replace(/-/g, "");
  if (!ID_RE.test(id)) return json({ error: "invalid_id", detail: "id must be 16-64 chars of [A-Za-z0-9_-]" }, 400);
  const recipients = cleanRecipients(body.recipients);
  if (!recipients) return json({ error: "invalid_recipients" }, 400);
  const sentAt = parseSentAt(body.sentAt, now);
  if (sentAt === null) return json({ error: "invalid_sentAt" }, 400);
  const source = ["onsend", "manual", "mobile-compose"].includes(body.source ?? "") ? body.source! : "onsend";
  const links = Array.isArray(body.links) ? body.links.filter((l) => typeof l === "string").slice(0, MAX_LINKS) : [];

  // Idempotent: re-registering the same id (e.g. send retried after a Smart Alerts
  // timeout) updates metadata instead of failing.
  await env.DB.prepare(
    `INSERT INTO messages (id, subject, recipients, sender, sent_at, created_at, source)
     VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7)
     ON CONFLICT (id) DO UPDATE SET subject = excluded.subject, recipients = excluded.recipients,
       sender = COALESCE(excluded.sender, messages.sender), sent_at = excluded.sent_at, source = excluded.source`,
  )
    .bind(id, String(body.subject ?? "").slice(0, 998), JSON.stringify(recipients), body.sender ?? null, sentAt, now, source)
    .run();

  const signature = body.sender ? await getSignature(env, body.sender) : null;
  return json(
    {
      id,
      sentAt,
      pixelUrl: `${url.origin}/o/${id}.gif`,
      trackedLinks: await trackedLinksFor(env, url.origin, id, links),
      signature,
    },
    201,
  );
}

const MAX_SIGNATURE = 10_000;
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

async function getSignature(env: Env, email: string): Promise<string | null> {
  const r = await env.DB.prepare("SELECT html FROM signatures WHERE email = ?1")
    .bind(email.trim().toLowerCase())
    .first<{ html: string }>();
  return r?.html ?? null;
}

/** GET/PUT/DELETE /signatures/:email - one HTML signature per sending address. */
async function handleSignature(req: Request, env: Env, rawEmail: string, now: number): Promise<Response> {
  const email = decodeURIComponent(rawEmail).trim().toLowerCase();
  if (!EMAIL_RE.test(email)) return json({ error: "invalid_email" }, 400);
  if (req.method === "GET") {
    const html = await getSignature(env, email);
    return html === null ? json({ error: "not_found" }, 404) : json({ email, html });
  }
  if (req.method === "PUT") {
    let body: { html?: unknown };
    try {
      body = (await req.json()) as { html?: unknown };
    } catch {
      return json({ error: "invalid_json" }, 400);
    }
    const html = typeof body.html === "string" ? body.html : "";
    if (html.length > MAX_SIGNATURE) return json({ error: "too_large", max: MAX_SIGNATURE }, 413);
    if (/<script|\son\w+\s*=|javascript:/i.test(html)) return json({ error: "unsafe_html" }, 400);
    await env.DB.prepare(
      `INSERT INTO signatures (email, html, updated_at) VALUES (?1, ?2, ?3)
       ON CONFLICT (email) DO UPDATE SET html = excluded.html, updated_at = excluded.updated_at`,
    )
      .bind(email, html, now)
      .run();
    return json({ ok: true, email });
  }
  if (req.method === "DELETE") {
    await env.DB.prepare("DELETE FROM signatures WHERE email = ?1").bind(email).run();
    return json({ ok: true });
  }
  return json({ error: "method_not_allowed" }, 405);
}

async function updateMessage(req: Request, env: Env, id: string): Promise<Response> {
  let body: RegisterBody;
  try {
    body = (await req.json()) as RegisterBody;
  } catch {
    return json({ error: "invalid_json" }, 400);
  }
  const sets: string[] = [];
  const vals: unknown[] = [];
  if (body.subject !== undefined) {
    sets.push(`subject = ?${vals.length + 1}`);
    vals.push(String(body.subject).slice(0, 998));
  }
  if (body.recipients !== undefined) {
    const r = cleanRecipients(body.recipients);
    if (!r) return json({ error: "invalid_recipients" }, 400);
    sets.push(`recipients = ?${vals.length + 1}`);
    vals.push(JSON.stringify(r));
  }
  if (body.sender !== undefined) {
    sets.push(`sender = ?${vals.length + 1}`);
    vals.push(String(body.sender).slice(0, 320) || null);
  }
  if (body.sentAt !== undefined) {
    const t = parseSentAt(body.sentAt, Date.now());
    if (t === null) return json({ error: "invalid_sentAt" }, 400);
    sets.push(`sent_at = ?${vals.length + 1}`);
    vals.push(t);
  }
  if (!sets.length) return json({ error: "nothing_to_update" }, 400);
  vals.push(id);
  const res = await env.DB.prepare(`UPDATE messages SET ${sets.join(", ")} WHERE id = ?${vals.length}`).bind(...vals).run();
  if (!res.meta.changes) return json({ error: "not_found" }, 404);
  return json({ ok: true });
}

interface MessageRow {
  id: string;
  subject: string;
  recipients: string;
  sender: string | null;
  sent_at: number;
  source: string;
  ignored_opens: number;
}
interface EventRow {
  message_id: string;
  at: number;
  ip: string | null;
  user_agent: string | null;
  country: string | null;
  as_org: string | null;
  classification: "human" | "automated";
  reason: string | null;
  url?: string;
}

function shapeEvent(e: EventRow) {
  return {
    at: e.at,
    ip: e.ip,
    userAgent: e.user_agent,
    country: e.country,
    network: e.as_org,
    classification: e.classification,
    reason: e.reason,
    ...(e.url !== undefined ? { url: e.url } : {}),
  };
}

async function listMessages(env: Env, url: URL): Promise<Response> {
  const limit = Math.min(Math.max(num(url.searchParams.get("limit") ?? undefined, 50), 1), 200);
  const offset = num(url.searchParams.get("offset") ?? undefined, 0);
  const sender = url.searchParams.get("sender");
  const onlyId = url.searchParams.get("id");

  const where: string[] = [];
  const binds: unknown[] = [];
  if (sender) {
    where.push(`lower(sender) = lower(?${binds.length + 1})`);
    binds.push(sender);
  }
  if (onlyId) {
    where.push(`id = ?${binds.length + 1}`);
    binds.push(onlyId);
  }
  const whereSql = where.length ? `WHERE ${where.join(" AND ")}` : "";
  const msgs = await env.DB.prepare(
    `SELECT id, subject, recipients, sender, sent_at, source, ignored_opens FROM messages ${whereSql}
     ORDER BY sent_at DESC LIMIT ?${binds.length + 1} OFFSET ?${binds.length + 2}`,
  )
    .bind(...binds, limit, offset)
    .all<MessageRow>();
  const rows = msgs.results ?? [];
  if (!rows.length) return json({ messages: [], limit, offset });

  const ids = rows.map((r) => r.id);
  const ph = ids.map((_, i) => `?${i + 1}`).join(",");
  const [opens, clicks] = await env.DB.batch<EventRow>([
    env.DB.prepare(
      `SELECT message_id, opened_at AS at, ip, user_agent, country, as_org, classification, reason
       FROM opens WHERE message_id IN (${ph}) ORDER BY opened_at`,
    ).bind(...ids),
    env.DB.prepare(
      `SELECT message_id, clicked_at AS at, ip, user_agent, country, as_org, classification, reason, url
       FROM clicks WHERE message_id IN (${ph}) ORDER BY clicked_at`,
    ).bind(...ids),
  ]);

  const byMsg = <T extends EventRow>(list: T[]) => {
    const m = new Map<string, T[]>();
    for (const e of list) (m.get(e.message_id) ?? m.set(e.message_id, []).get(e.message_id)!).push(e);
    return m;
  };
  const openMap = byMsg(opens.results ?? []);
  const clickMap = byMsg(clicks.results ?? []);

  const messages = rows.map((r) => {
    const o = openMap.get(r.id) ?? [];
    const c = clickMap.get(r.id) ?? [];
    const humanOpens = o.filter((e) => e.classification === "human");
    const humanClicks = c.filter((e) => e.classification === "human");
    const status = humanClicks.length
      ? "clicked"
      : humanOpens.length
        ? "opened"
        : o.length || c.length
          ? "automated_only"
          : "not_opened";
    return {
      id: r.id,
      subject: r.subject,
      recipients: JSON.parse(r.recipients) as string[],
      sender: r.sender,
      sentAt: r.sent_at,
      source: r.source,
      status,
      summary: {
        humanOpens: humanOpens.length,
        automatedOpens: o.length - humanOpens.length,
        ignoredSenderOpens: r.ignored_opens,
        humanClicks: humanClicks.length,
        automatedClicks: c.length - humanClicks.length,
        firstHumanOpenAt: humanOpens[0]?.at ?? null,
        lastHumanOpenAt: humanOpens.at(-1)?.at ?? null,
      },
      opens: o.map(shapeEvent),
      clicks: c.map(shapeEvent),
    };
  });
  return json({ messages, limit, offset });
}

async function logOpen(env: Env, req: Request, id: string, now: number): Promise<void> {
  const msg = await env.DB.prepare("SELECT sent_at FROM messages WHERE id = ?1").bind(id).first<{ sent_at: number }>();
  if (!msg) return;
  const fp = fingerprint(req);
  if (await isFromSender(env, fp, now)) {
    await env.DB.prepare("UPDATE messages SET ignored_opens = ignored_opens + 1 WHERE id = ?1").bind(id).run();
    return;
  }
  const c = classify(fp, now, msg.sent_at, num(env.AUTOMATED_WINDOW_SECONDS, 10) * 1000);
  await env.DB.prepare(
    `INSERT INTO opens (message_id, opened_at, ip, user_agent, asn, as_org, country, classification, reason)
     VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9)`,
  )
    .bind(id, now, fp.ip, fp.userAgent.slice(0, 512), fp.asn, fp.asOrg, country(req), c.classification, c.reason)
    .run();
}

async function handleClick(req: Request, env: Env, ctx: ExecutionContext, id: string, url: URL, now: number) {
  const target = url.searchParams.get("u") ?? "";
  const sig = url.searchParams.get("s") ?? "";
  if (!ID_RE.test(id) || !isHttpUrl(target)) return new Response("Invalid link", { status: 400 });
  const expected = await hmacHex(env.LINK_SIGNING_SECRET, `${id}\n${target}`);
  // Never redirect to an unsigned URL: that would make this an open redirect.
  if (!timingSafeEqual(sig, expected)) return new Response("Invalid link signature", { status: 400 });

  ctx.waitUntil(
    (async () => {
      const msg = await env.DB.prepare("SELECT sent_at FROM messages WHERE id = ?1").bind(id).first<{ sent_at: number }>();
      if (!msg) return;
      const fp = fingerprint(req);
      if (await isFromSender(env, fp, now)) return;
      const c = classify(fp, now, msg.sent_at, num(env.AUTOMATED_WINDOW_SECONDS, 10) * 1000);
      await env.DB.prepare(
        `INSERT INTO clicks (message_id, clicked_at, url, ip, user_agent, asn, as_org, country, classification, reason)
         VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, ?10)`,
      )
        .bind(id, now, target.slice(0, 2048), fp.ip, fp.userAgent.slice(0, 512), fp.asn, fp.asOrg, country(req), c.classification, c.reason)
        .run();
    })().catch((e) => console.error("click log failed", e)),
  );
  return new Response(null, { status: 302, headers: { Location: target, ...NO_CACHE, "Referrer-Policy": "no-referrer" } });
}

export async function purgeOld(env: Env, now = Date.now()): Promise<void> {
  const cutoff = now - num(env.RETENTION_DAYS, 90) * DAY_MS;
  const fpCutoff = now - num(env.SENDER_FINGERPRINT_DAYS, 30) * DAY_MS;
  await env.DB.batch([
    env.DB.prepare("DELETE FROM opens WHERE message_id IN (SELECT id FROM messages WHERE sent_at < ?1)").bind(cutoff),
    env.DB.prepare("DELETE FROM clicks WHERE message_id IN (SELECT id FROM messages WHERE sent_at < ?1)").bind(cutoff),
    env.DB.prepare("DELETE FROM messages WHERE sent_at < ?1").bind(cutoff),
    // Belt and braces: events older than retention even if their message row is newer.
    env.DB.prepare("DELETE FROM opens WHERE opened_at < ?1").bind(cutoff),
    env.DB.prepare("DELETE FROM clicks WHERE clicked_at < ?1").bind(cutoff),
    env.DB.prepare("DELETE FROM sender_fingerprints WHERE last_seen < ?1").bind(fpCutoff),
    env.DB.prepare("DELETE FROM diag WHERE created_at < ?1").bind(now - 7 * DAY_MS),
  ]);
}

// ---------------------------------------------------------------- router

export default {
  async fetch(req: Request, env: Env, ctx: ExecutionContext): Promise<Response> {
    const url = new URL(req.url);
    const path = url.pathname;
    const now = Date.now();

    // Tracking pixel: always return the GIF, log in the background.
    const pixel = /^\/o\/([^/]+)\.gif$/.exec(path);
    if (pixel && (req.method === "GET" || req.method === "HEAD")) {
      const id = pixel[1];
      if (req.method === "GET" && ID_RE.test(id)) {
        ctx.waitUntil(logOpen(env, req, id, now).catch((e) => console.error("open log failed", e)));
      }
      return new Response(req.method === "HEAD" ? null : GIF_BYTES, {
        headers: { "Content-Type": "image/gif", "Content-Length": String(GIF_BYTES.length), ...NO_CACHE },
      });
    }

    const click = /^\/l\/([^/]+)$/.exec(path);
    if (click && req.method === "GET") return handleClick(req, env, ctx, click[1], url, now);

    if (path === "/health") return json({ ok: true });

    // Add-in diagnostics (steps reached by event handlers). Logged only, never stored.
    if (path === "/diag") {
      const cors = corsHeaders(req, env);
      if (req.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
      if (req.method !== "POST") return json({ error: "method_not_allowed" }, 405, cors);
      if (!isAuthorized(req, env)) return json({ error: "unauthorized" }, 401, cors);
      const body = (await req.text()).slice(0, 8000);
      const ua = req.headers.get("User-Agent");
      console.log(JSON.stringify({ diag: true, ua, body }));
      await env.DB.prepare("INSERT INTO diag (created_at, user_agent, body) VALUES (?1, ?2, ?3)")
        .bind(now, ua?.slice(0, 512) ?? null, body)
        .run();
      return new Response(null, { status: 204, headers: cors });
    }

    // ---- authenticated API
    const sigPath = /^\/signatures\/([^/]+)$/.exec(path);
    if (sigPath) {
      const cors = corsHeaders(req, env);
      if (req.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
      if (!isAuthorized(req, env)) return json({ error: "unauthorized" }, 401, cors);
      const res = await handleSignature(req, env, sigPath[1], now);
      for (const [k, v] of Object.entries(cors)) res.headers.set(k, v);
      return res;
    }

    const msgPath = /^\/messages(?:\/([^/]+))?$/.exec(path);
    if (msgPath) {
      const cors = corsHeaders(req, env);
      if (req.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
      if (!isAuthorized(req, env)) return json({ error: "unauthorized" }, 401, cors);
      // On writes, record the sender's IP/UA *before* responding: the add-in inserts the
      // pixel right after this call and the sender's own client may fetch it immediately
      // (e.g. Outlook mobile renders the signature while composing).
      const fpWrite = recordSenderFingerprint(env, req, now).catch((e) => console.error("fingerprint failed", e));
      if (req.method === "GET") ctx.waitUntil(fpWrite);
      else await fpWrite;

      let res: Response;
      const id = msgPath[1];
      if (!id && req.method === "POST") res = await registerMessage(req, env, url, now);
      else if (!id && req.method === "GET") res = await listMessages(env, url);
      else if (id && req.method === "PATCH") res = await updateMessage(req, env, id);
      else if (id && req.method === "GET") {
        url.searchParams.set("id", id);
        res = await listMessages(env, url);
        const body = (await res.json()) as { messages: unknown[] };
        res = body.messages.length ? json(body.messages[0]) : json({ error: "not_found" }, 404);
      } else res = json({ error: "method_not_allowed" }, 405);

      for (const [k, v] of Object.entries(cors)) res.headers.set(k, v);
      return res;
    }

    return new Response("Not found", { status: 404 });
  },

  async scheduled(_event: ScheduledController, env: Env, ctx: ExecutionContext): Promise<void> {
    ctx.waitUntil(purgeOld(env));
  },
} satisfies ExportedHandler<Env>;
