import { authenticate, handleMe, handleSignOut, handleUsers, internalRecipients, neverTrackMatches, type User } from "./auth";
import { handleAuthConfig, handleMicrosoftSignIn } from "./microsoft";
import type { ApiCall } from "./claude";
import { connectorApproval, connectorAuthorize, connectorProvider, listConnectors, makeMcpHandler, revokeAllConnectors, revokeConnector } from "./connector";
import { classify, type RequestFingerprint } from "./classify";
import { scoreRecipients } from "./engagement";
import { loadMessages, VISIBLE } from "./messages";
import { alertFirstClick, alertFirstOpen, buildDigest, notifyUser, runDigests } from "./notify";
import {
  allTrackingOrigins,
  MAX_EVENTS_PER_MESSAGE,
  corsHeaders,
  country,
  DAY_MS,
  EMAIL_RE,
  fingerprint,
  hmacHex,
  ID_RE,
  isHttpUrl,
  json,
  num,
  randomHex,
  readJson,
  timingSafeEqual,
  trackingOrigin,
  type Env,
} from "./util";
import { getVapidKeys, isPushEndpoint } from "./webpush";

export type { Env } from "./util";

const MAX_RECIPIENTS = 500;
const MAX_LINKS = 200;
const MAX_BATCH = 50;
const MAX_SIGNATURE = 10_000;

// 42-byte transparent 1x1 GIF.
const GIF_BYTES = Uint8Array.from(atob("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7"), (c) => c.charCodeAt(0));

const NO_CACHE = {
  "Cache-Control": "no-store, no-cache, must-revalidate, private, max-age=0",
  Pragma: "no-cache",
  Expires: "0",
};

// ---------------------------------------------------------------- sender detection

/** Remember the IP, user agent and network of an authenticated caller: that user's own devices. */
async function recordSenderFingerprint(env: Env, req: Request, userId: string, now: number): Promise<void> {
  const fp = fingerprint(req);
  if (!fp.ip) return;
  await env.DB.prepare(
    `INSERT INTO sender_fingerprints (user_id, ip, user_agent, last_seen, asn) VALUES (?1, ?2, ?3, ?4, ?5)
     ON CONFLICT (user_id, ip, user_agent) DO UPDATE SET last_seen = excluded.last_seen, asn = COALESCE(excluded.asn, sender_fingerprints.asn)`,
  )
    .bind(userId, fp.ip, fp.userAgent, now, fp.asn)
    .run();
}

/** "2600:4040:b64d:8900:6074:..." -> "2600:4040:b64d:8900:" (devices on one home/office network share a /64). */
export function ipv6Prefix64(ip: string | null): string | null {
  if (!ip || !ip.includes(":")) return null;
  const parts = ip.split(":");
  if (parts.length < 5 || parts.slice(0, 4).some((x) => x === "")) return null;
  return parts.slice(0, 4).join(":").toLowerCase() + ":";
}

/**
 * Is this request from one of the account's own devices? SENDER_MATCH modes:
 *   ip_or_ua_network (default): same IP (or same IPv6 /64), or same user agent on the same
 *       network (ASN) as a known device. A user agent alone is not enough: everyone on the
 *       same Outlook or browser version has an identical one.
 *   ip_or_ua: same IP, or same user agent anywhere (also hides recipients on the same app version)
 *   ip: same IP (or IPv6 /64) only        off: never
 */
async function isFromSender(env: Env, fp: RequestFingerprint, userId: string, now: number): Promise<boolean> {
  const mode = (env.SENDER_MATCH ?? "ip_or_ua_network").toLowerCase();
  if (mode === "off") return false;
  const since = now - num(env.SENDER_FINGERPRINT_DAYS, 30) * DAY_MS;
  const prefix = ipv6Prefix64(fp.ip);
  const ipMatch = "(ip = ?2 OR (?3 <> '' AND lower(ip) LIKE ?3 || '%'))";
  const uaMatch =
    mode === "ip" ? "0" : mode === "ip_or_ua" ? "(?4 <> '' AND user_agent = ?4)" : "(?4 <> '' AND user_agent = ?4 AND ?5 IS NOT NULL AND asn = ?5)";
  return !!(await env.DB.prepare(
    `SELECT 1 FROM sender_fingerprints WHERE user_id = ?1 AND last_seen >= ?6 AND (${ipMatch} OR ${uaMatch}) LIMIT 1`,
  )
    .bind(userId, fp.ip ?? "", prefix ?? "", fp.userAgent, fp.asn, since)
    .first());
}

// ---------------------------------------------------------------- helpers

async function trackedLinksFor(env: Env, origin: string, id: string, links: string[]) {
  const out: Record<string, string> = {};
  for (const link of links) {
    if (!isHttpUrl(link)) continue;
    const s = await hmacHex(env.LINK_SIGNING_SECRET, `${id}\n${link}`);
    out[link] = `${origin}/l/${id}?u=${encodeURIComponent(link)}&s=${s}`;
  }
  return out;
}

interface RegisterBody {
  id?: string;
  subject?: string;
  recipients?: string[];
  sender?: string;
  sentAt?: number | string;
  source?: string;
  links?: string[];
  tag?: string | null;
  /** Tracking ids already present in the body: lets a pre-registered individual copy keep its id. */
  candidateIds?: string[];
  /** PATCH only: tick the email off (or back onto) the follow-up suggestions. */
  followUpDone?: boolean;
}

function parseSentAt(v: unknown, now: number): number | null {
  if (v === undefined || v === null || v === "") return now;
  const t = typeof v === "number" ? v : Date.parse(String(v));
  if (!Number.isFinite(t)) return null;
  if (Math.abs(t - now) > 7 * DAY_MS) return null;
  return Math.min(t, now);
}

function cleanRecipients(v: unknown): string[] | null {
  if (v === undefined) return [];
  if (!Array.isArray(v) || v.length > MAX_RECIPIENTS) return null;
  return v.filter((x): x is string => typeof x === "string").map((s) => s.trim().slice(0, 320)).filter(Boolean);
}

/** decodeURIComponent that returns null instead of throwing on malformed input. */
function safeDecode(v: string): string | null {
  try {
    return decodeURIComponent(v);
  } catch {
    return null;
  }
}

function cleanTag(v: unknown): string | null | undefined {
  if (v === undefined) return undefined;
  if (v === null) return null;
  const t = String(v).trim().replace(/\s+/g, " ").slice(0, 80);
  return t || null;
}

const cleanLinks = (v: unknown): string[] =>
  Array.isArray(v) ? v.filter((l): l is string => typeof l === "string").slice(0, MAX_LINKS) : [];

async function getSignature(env: Env, userId: string, email: string): Promise<string | null> {
  const r = await env.DB.prepare("SELECT html FROM signatures WHERE user_id = ?1 AND email = ?2")
    .bind(userId, email.trim().toLowerCase())
    .first<{ html: string }>();
  return r?.html ?? null;
}

async function deleteMessage(env: Env, userId: string, id: string): Promise<boolean> {
  const own = await env.DB.prepare("SELECT 1 FROM messages WHERE id = ?1 AND user_id = ?2").bind(id, userId).first();
  if (!own) return false;
  await env.DB.batch([
    env.DB.prepare("DELETE FROM opens WHERE message_id = ?1").bind(id),
    env.DB.prepare("DELETE FROM clicks WHERE message_id = ?1").bind(id),
    env.DB.prepare("DELETE FROM messages WHERE id = ?1").bind(id),
  ]);
  return true;
}

/** Domains whose people are colleagues: INTERNAL_DOMAINS, or the sign-in domains when that is unset. */
function internalDomains(env: Env): string[] {
  const raw = env.INTERNAL_DOMAINS ?? env.ALLOWED_DOMAINS ?? "";
  if (raw.trim().toLowerCase() === "none") return [];
  return raw
    .split(",")
    .map((d) => d.trim().toLowerCase().replace(/^@/, ""))
    .filter(Boolean);
}

/** True when the email goes to colleagues only and this person has not asked to track those. */
function colleaguesOnly(env: Env, user: User, recipients: string[]): boolean {
  if (user.settings.trackInternal || !recipients.length) return false;
  return internalRecipients(internalDomains(env), recipients).length === recipients.length;
}

const mcpHandler = makeMcpHandler((env, ctx, user, origin) => apiFor(env, ctx, user, origin));

// ---------------------------------------------------------------- messages

async function registerMessage(req: Request, env: Env, user: User, url: URL, now: number): Promise<Response> {
  const body = await readJson<RegisterBody>(req);
  if (!body) return json({ error: "invalid_json" }, 400);
  let id = body.id ?? randomHex(16);
  if (!ID_RE.test(id)) return json({ error: "invalid_id", detail: "id must be 16-64 chars of [A-Za-z0-9_-]" }, 400);
  const recipients = cleanRecipients(body.recipients);
  if (!recipients) return json({ error: "invalid_recipients" }, 400);
  const sentAt = parseSentAt(body.sentAt, now);
  if (sentAt === null) return json({ error: "invalid_sentAt" }, 400);
  const source = ["onsend", "manual", "mobile-compose", "individual", "claude"].includes(body.source ?? "") ? body.source! : "onsend";
  const tag = cleanTag(body.tag);
  const sender = typeof body.sender === "string" ? body.sender.slice(0, 320) : null;

  // "Never track" list: nothing is stored and the client must not insert a pixel.
  const blocked = neverTrackMatches(user.settings.neverTrack, recipients);
  if (blocked.length) {
    await deleteMessage(env, user.id, id);
    return json({ tracked: false, reason: "never_track", matched: blocked, signature: sender ? await getSignature(env, user.id, sender) : null });
  }
  // Colleagues only: same handling. An email that also goes to someone outside is tracked as usual.
  if (colleaguesOnly(env, user, recipients)) {
    await deleteMessage(env, user.id, id);
    return json({ tracked: false, reason: "internal", matched: recipients, signature: sender ? await getSignature(env, user.id, sender) : null });
  }

  // An individual copy created by /messages/batch already carries its pixel: keep that id.
  // Only for the same single recipient, and only while the copy is unconfirmed (still a draft,
  // or flipped to sent by an outside open within a day), so that a later reply or forward that
  // merely quotes a tracked email never takes over its record.
  const candidates = (Array.isArray(body.candidateIds) ? body.candidateIds : []).filter((c) => typeof c === "string" && ID_RE.test(c)).slice(0, 20);
  if (candidates.length && recipients.length === 1) {
    const ph = candidates.map((_, i) => `?${i + 4}`).join(",");
    const draft = await env.DB.prepare(
      `SELECT id FROM messages
       WHERE user_id = ?1 AND source = 'individual' AND lower(recipients) = lower(?2)
         AND (state = 'draft' OR (sent_at = created_at AND created_at >= ?3))
         AND id IN (${ph}) ORDER BY created_at DESC LIMIT 1`,
    )
      .bind(user.id, JSON.stringify(recipients), now - DAY_MS, ...candidates)
      .first<{ id: string }>();
    if (draft) id = draft.id;
  }

  // Idempotent per user: re-registering the same id updates it. Another user's id is never touched.
  const res = await env.DB.prepare(
    `INSERT INTO messages (id, user_id, subject, recipients, sender, sent_at, created_at, source, tag, state)
     VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, 'sent')
     ON CONFLICT (id) DO UPDATE SET subject = excluded.subject, recipients = excluded.recipients,
       sender = COALESCE(excluded.sender, messages.sender), sent_at = excluded.sent_at,
       source = CASE WHEN messages.source = 'individual' THEN 'individual' ELSE excluded.source END,
       tag = COALESCE(excluded.tag, messages.tag), state = 'sent'
     WHERE messages.user_id = excluded.user_id`,
  )
    .bind(id, user.id, String(body.subject ?? "").slice(0, 998), JSON.stringify(recipients), sender, sentAt, now, source, tag ?? null)
    .run();
  if (!res.meta.changes) return json({ error: "id_in_use" }, 409);

  const origin = trackingOrigin(env, url.origin, sender);
  return json(
    {
      id,
      tracked: true,
      sentAt,
      pixelUrl: `${origin}/o/${id}.gif`,
      trackedLinks: await trackedLinksFor(env, origin, id, cleanLinks(body.links)),
      signature: sender ? await getSignature(env, user.id, sender) : null,
      origins: allTrackingOrigins(env, url.origin),
    },
    201,
  );
}

/**
 * POST /messages/batch: pre-registers one copy per recipient for "send individually".
 * Copies stay drafts until their own send (or first outside open) confirms them.
 */
async function registerBatch(req: Request, env: Env, user: User, url: URL, now: number): Promise<Response> {
  const body = await readJson<RegisterBody>(req);
  if (!body) return json({ error: "invalid_json" }, 400);
  const all = cleanRecipients(body.recipients);
  if (!all || !all.length) return json({ error: "invalid_recipients" }, 400);
  const recipients = [...new Map(all.map((r) => [r.toLowerCase(), r])).values()];
  if (recipients.length > MAX_BATCH) return json({ error: "too_many_recipients", max: MAX_BATCH }, 400);
  // Each copy goes to one person, so a colleague's copy would be a colleagues-only email: skip those too.
  const skipped = [
    ...new Set([...neverTrackMatches(user.settings.neverTrack, recipients), ...recipients.filter((r) => colleaguesOnly(env, user, [r]))]),
  ];
  const skipSet = new Set(skipped.map((s) => s.toLowerCase()));
  const tag = cleanTag(body.tag) ?? null;
  const sender = typeof body.sender === "string" ? body.sender.slice(0, 320) : null;
  const subject = String(body.subject ?? "").slice(0, 998);
  const links = cleanLinks(body.links);
  const origin = trackingOrigin(env, url.origin, sender);
  const groupId = `g_${randomHex(8)}`;

  const items: { recipient: string; id: string; pixelUrl: string; trackedLinks: Record<string, string> }[] = [];
  const stmts: D1PreparedStatement[] = [];
  for (const r of recipients) {
    if (skipSet.has(r.toLowerCase())) continue;
    const id = randomHex(16);
    stmts.push(
      env.DB.prepare(
        `INSERT INTO messages (id, user_id, subject, recipients, sender, sent_at, created_at, source, tag, group_id, state)
         VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?6, 'individual', ?7, ?8, 'draft')`,
      ).bind(id, user.id, subject, JSON.stringify([r]), sender, now, tag, groupId),
    );
    items.push({ recipient: r, id, pixelUrl: `${origin}/o/${id}.gif`, trackedLinks: await trackedLinksFor(env, origin, id, links) });
  }
  if (stmts.length) await env.DB.batch(stmts);
  return json({ groupId, items, skipped, origins: allTrackingOrigins(env, url.origin) }, 201);
}

async function updateMessage(req: Request, env: Env, user: User, id: string): Promise<Response> {
  const body = await readJson<RegisterBody>(req);
  if (!body) return json({ error: "invalid_json" }, 400);
  const sets: string[] = [];
  const vals: unknown[] = [];
  const set = (col: string, v: unknown) => {
    sets.push(`${col} = ?${vals.length + 1}`);
    vals.push(v);
  };
  if (body.subject !== undefined) set("subject", String(body.subject).slice(0, 998));
  if (body.recipients !== undefined) {
    const r = cleanRecipients(body.recipients);
    if (!r) return json({ error: "invalid_recipients" }, 400);
    const blocked = neverTrackMatches(user.settings.neverTrack, r);
    if (blocked.length) {
      // A never-track recipient was added to a tracked draft: drop it; the client removes the pixel.
      await deleteMessage(env, user.id, id);
      return json({ ok: true, tracked: false, reason: "never_track", matched: blocked });
    }
    if (colleaguesOnly(env, user, r)) {
      // The recipients are now colleagues only: same handling; tracking restarts if someone outside is added.
      await deleteMessage(env, user.id, id);
      return json({ ok: true, tracked: false, reason: "internal", matched: r });
    }
    set("recipients", JSON.stringify(r));
  }
  if (body.sender !== undefined) set("sender", String(body.sender).slice(0, 320) || null);
  if (body.tag !== undefined) set("tag", cleanTag(body.tag) ?? null);
  if (body.sentAt !== undefined) {
    const t = parseSentAt(body.sentAt, Date.now());
    if (t === null) return json({ error: "invalid_sentAt" }, 400);
    set("sent_at", t);
  }
  if (body.followUpDone !== undefined) {
    if (typeof body.followUpDone !== "boolean") return json({ error: "invalid_followUpDone" }, 400);
    set("follow_up_done_at", body.followUpDone ? Date.now() : null);
  }
  if (!sets.length) return json({ error: "nothing_to_update" }, 400);
  vals.push(id, user.id);
  const res = await env.DB.prepare(
    `UPDATE messages SET ${sets.join(", ")} WHERE id = ?${vals.length - 1} AND user_id = ?${vals.length}`,
  )
    .bind(...vals)
    .run();
  if (!res.meta.changes) return json({ error: "not_found" }, 404);
  return json({ ok: true, tracked: true });
}

async function listMessages(env: Env, user: User, url: URL): Promise<Response> {
  const q = url.searchParams;
  const limit = Math.min(Math.max(Math.floor(num(q.get("limit"), 50)), 1), 200);
  const offset = Math.floor(num(q.get("offset"), 0));
  const where: string[] = ["m.user_id = ?1"];
  const binds: unknown[] = [user.id];
  const add = (sql: string, v: unknown) => {
    binds.push(v);
    where.push(sql.replace("?", `?${binds.length}`));
  };
  const ids = (q.get("ids") ?? "").split(",").map((s) => s.trim()).filter((s) => ID_RE.test(s)).slice(0, 20);
  if (ids.length) {
    // Direct lookups (e.g. "status of the email I'm looking at") include drafts.
    where.push(`m.id IN (${ids.map((_, i) => `?${binds.length + i + 1}`).join(",")})`);
    binds.push(...ids);
  } else {
    where.push(VISIBLE);
  }
  if (q.get("sender")) add("lower(m.sender) = lower(?)", q.get("sender"));
  if (q.get("tag")) add("m.tag = ?", q.get("tag"));
  if (q.get("group")) add("m.group_id = ?", q.get("group"));
  const messages = await loadMessages(env, where.join(" AND "), binds, limit, offset);
  return json({ messages, limit, offset });
}

// ---------------------------------------------------------------- deals

async function listDeals(env: Env, user: User): Promise<Response> {
  const rows = await env.DB.prepare(
    `SELECT m.tag AS tag, COUNT(*) AS messages, MAX(m.sent_at) AS lastSentAt,
       SUM(EXISTS (SELECT 1 FROM opens o WHERE o.message_id = m.id AND o.classification = 'human')) AS opened,
       SUM(EXISTS (SELECT 1 FROM clicks c WHERE c.message_id = m.id AND c.classification = 'human')) AS clicked
     FROM messages m WHERE m.user_id = ?1 AND m.tag IS NOT NULL AND ${VISIBLE}
     GROUP BY m.tag ORDER BY lastSentAt DESC LIMIT 200`,
  )
    .bind(user.id)
    .all<{ tag: string; messages: number; lastSentAt: number; opened: number; clicked: number }>();
  return json({ deals: rows.results ?? [] });
}

async function dealDetail(env: Env, user: User, tag: string, now: number): Promise<Response> {
  const totals = await env.DB.prepare(
    `SELECT COUNT(*) AS messages,
       COALESCE(SUM(EXISTS (SELECT 1 FROM opens o WHERE o.message_id = m.id AND o.classification = 'human')), 0) AS opened,
       COALESCE(SUM(EXISTS (SELECT 1 FROM clicks c WHERE c.message_id = m.id AND c.classification = 'human')), 0) AS clicked
     FROM messages m WHERE m.user_id = ?1 AND m.tag = ?2 AND ${VISIBLE}`,
  )
    .bind(user.id, tag)
    .first<{ messages: number; opened: number; clicked: number }>();
  if (!totals?.messages) return json({ error: "not_found" }, 404);
  // Recipient ranking and the email list use the 500 most recent emails of the deal.
  const messages = await loadMessages(env, `m.user_id = ?1 AND m.tag = ?2 AND ${VISIBLE}`, [user.id, tag], 500);
  return json({ tag, totals, recipients: scoreRecipients(messages, now), messages });
}

// ---------------------------------------------------------------- signatures

async function handleSignature(req: Request, env: Env, user: User, rawEmail: string, now: number): Promise<Response> {
  const email = (safeDecode(rawEmail) ?? "").trim().toLowerCase();
  if (!EMAIL_RE.test(email)) return json({ error: "invalid_email" }, 400);
  if (req.method === "GET") {
    const html = await getSignature(env, user.id, email);
    return html === null ? json({ error: "not_found" }, 404) : json({ email, html });
  }
  if (req.method === "PUT") {
    const body = await readJson<{ html?: unknown }>(req);
    if (!body) return json({ error: "invalid_json" }, 400);
    const html = typeof body.html === "string" ? body.html : "";
    if (html.length > MAX_SIGNATURE) return json({ error: "too_large", max: MAX_SIGNATURE }, 413);
    if (/<script|\son\w+\s*=|javascript:/i.test(html)) return json({ error: "unsafe_html" }, 400);
    await env.DB.prepare(
      `INSERT INTO signatures (user_id, email, html, updated_at) VALUES (?1, ?2, ?3, ?4)
       ON CONFLICT (user_id, email) DO UPDATE SET html = excluded.html, updated_at = excluded.updated_at`,
    )
      .bind(user.id, email, html, now)
      .run();
    return json({ ok: true, email });
  }
  if (req.method === "DELETE") {
    await env.DB.prepare("DELETE FROM signatures WHERE user_id = ?1 AND email = ?2").bind(user.id, email).run();
    return json({ ok: true });
  }
  return json({ error: "method_not_allowed" }, 405);
}

// ---------------------------------------------------------------- push

async function handlePush(req: Request, env: Env, user: User, action: string, now: number): Promise<Response> {
  if (action === "key" && req.method === "GET") return json({ publicKey: (await getVapidKeys(env)).publicKey });

  if (action === "subscriptions" && req.method === "GET") {
    const rows = await env.DB.prepare(
      "SELECT endpoint, label, origin, created_at, last_ok, fail_count FROM push_subscriptions WHERE user_id = ?1 ORDER BY created_at",
    )
      .bind(user.id)
      .all<{ endpoint: string; label: string | null; origin: string | null; created_at: number; last_ok: number | null; fail_count: number }>();
    return json({
      subscriptions: (rows.results ?? []).map((r) => ({
        endpoint: r.endpoint, label: r.label, createdAt: r.created_at, lastOk: r.last_ok, failCount: r.fail_count,
      })),
    });
  }

  if (action === "subscribe" && (req.method === "POST" || req.method === "DELETE")) {
    const body = await readJson<{ endpoint?: string; keys?: { p256dh?: string; auth?: string }; label?: string; origin?: string }>(req);
    if (!body?.endpoint) return json({ error: "invalid_subscription" }, 400);
    if (req.method === "DELETE") {
      await env.DB.prepare("DELETE FROM push_subscriptions WHERE endpoint = ?1 AND user_id = ?2").bind(body.endpoint, user.id).run();
      return json({ ok: true });
    }
    if (!isPushEndpoint(body.endpoint)) return json({ error: "unsupported_push_service" }, 400);
    if (!body.keys?.p256dh || !body.keys.auth) return json({ error: "invalid_subscription" }, 400);
    const origin = typeof body.origin === "string" && /^https:\/\/[^/]+$/.test(body.origin) ? body.origin : null;
    await env.DB.prepare(
      `INSERT INTO push_subscriptions (endpoint, user_id, p256dh, auth, origin, label, created_at)
       VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7)
       ON CONFLICT (endpoint) DO UPDATE SET user_id = excluded.user_id, p256dh = excluded.p256dh, auth = excluded.auth,
         origin = excluded.origin, label = excluded.label, fail_count = 0`,
    )
      .bind(body.endpoint, user.id, body.keys.p256dh, body.keys.auth, origin, String(body.label ?? "").slice(0, 120) || null, now)
      .run();
    return json({ ok: true }, 201);
  }

  if (action === "test" && req.method === "POST") {
    const result = await notifyUser(env, user, {
      kind: "test",
      title: "Email Tracker",
      body: "Notifications are working. You'll be told when a tracked email is opened or a link is clicked.",
      tag: "test",
    });
    return json(result);
  }
  return json({ error: "not_found" }, 404);
}

// ---------------------------------------------------------------- public tracking endpoints

interface TrackedRow {
  id: string;
  user_id: string;
  subject: string;
  recipients: string;
  sent_at: number;
  state: string;
  alerted_open_at: number | null;
  alerted_click_at: number | null;
}

const TRACKED_COLS = "id, user_id, subject, recipients, sent_at, state, alerted_open_at, alerted_click_at";

async function logOpen(env: Env, req: Request, id: string, now: number): Promise<void> {
  const msg = await env.DB.prepare(`SELECT ${TRACKED_COLS} FROM messages WHERE id = ?1`).bind(id).first<TrackedRow>();
  if (!msg) return;
  const fp = fingerprint(req);
  if (await isFromSender(env, fp, msg.user_id, now)) {
    await env.DB.prepare("UPDATE messages SET ignored_opens = ignored_opens + 1 WHERE id = ?1").bind(id).run();
    return;
  }
  // An individual copy that was sent without the on-send step: an outside open proves it went out.
  if (msg.state === "draft") await env.DB.prepare("UPDATE messages SET state = 'sent' WHERE id = ?1").bind(id).run();
  const c = classify(fp, now, msg.sent_at, num(env.AUTOMATED_WINDOW_SECONDS, 10) * 1000);
  // Capped per email: the pixel is public, so without a cap anyone holding one email could fill the database.
  const ins = await env.DB.prepare(
    `INSERT INTO opens (message_id, opened_at, ip, user_agent, asn, as_org, country, classification, confidence, reason)
     SELECT ?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, ?10
     WHERE (SELECT COUNT(*) FROM opens WHERE message_id = ?1) < ?11`,
  )
    .bind(id, now, fp.ip, fp.userAgent.slice(0, 512), fp.asn, fp.asOrg, country(req), c.classification, c.confidence, c.reason, MAX_EVENTS_PER_MESSAGE)
    .run();
  if (!ins.meta.changes) return;
  if (c.classification === "human" && !msg.alerted_open_at) {
    await alertFirstOpen(env, msg, { at: now, confidence: c.confidence, reason: c.reason, country: country(req), network: fp.asOrg });
  }
}

async function logClick(env: Env, req: Request, id: string, target: string, now: number): Promise<void> {
  const msg = await env.DB.prepare(`SELECT ${TRACKED_COLS} FROM messages WHERE id = ?1`).bind(id).first<TrackedRow>();
  if (!msg) return;
  const fp = fingerprint(req);
  if (await isFromSender(env, fp, msg.user_id, now)) return;
  if (msg.state === "draft") await env.DB.prepare("UPDATE messages SET state = 'sent' WHERE id = ?1").bind(id).run();
  let c = classify(fp, now, msg.sent_at, num(env.AUTOMATED_WINDOW_SECONDS, 10) * 1000);
  // Apple's mail privacy relay downloads images but never follows links, so a click that
  // looks like it is a scanner: for clicks there is no "uncertain".
  if (c.classification === "uncertain") c = { classification: "automated", confidence: "none", reason: c.reason };
  const ins = await env.DB.prepare(
    `INSERT INTO clicks (message_id, clicked_at, url, ip, user_agent, asn, as_org, country, classification, confidence, reason)
     SELECT ?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, ?10, ?11
     WHERE (SELECT COUNT(*) FROM clicks WHERE message_id = ?1) < ?12`,
  )
    .bind(id, now, target.slice(0, 2048), fp.ip, fp.userAgent.slice(0, 512), fp.asn, fp.asOrg, country(req), c.classification, c.confidence, c.reason, MAX_EVENTS_PER_MESSAGE)
    .run();
  if (!ins.meta.changes) return;
  if (c.classification === "human" && !msg.alerted_click_at) await alertFirstClick(env, msg, { at: now, url: target });
}

async function handleClick(req: Request, env: Env, ctx: ExecutionContext, id: string, url: URL, now: number) {
  const target = url.searchParams.get("u") ?? "";
  const sig = url.searchParams.get("s") ?? "";
  if (!ID_RE.test(id) || !isHttpUrl(target)) return new Response("Invalid link", { status: 400 });
  const expected = await hmacHex(env.LINK_SIGNING_SECRET, `${id}\n${target}`);
  // Never redirect to an unsigned URL: that would make this an open redirect.
  if (!timingSafeEqual(sig, expected)) return new Response("Invalid link signature", { status: 400 });
  ctx.waitUntil(logClick(env, req, id, target, now).catch((e) => console.error("click log failed", e)));
  return new Response(null, { status: 302, headers: { Location: target, ...NO_CACHE, "Referrer-Policy": "no-referrer" } });
}

// ---------------------------------------------------------------- maintenance

export async function purgeOld(env: Env, now = Date.now()): Promise<void> {
  const cutoff = now - num(env.RETENTION_DAYS, 90) * DAY_MS;
  const fpCutoff = now - num(env.SENDER_FINGERPRINT_DAYS, 30) * DAY_MS;
  const draftCutoff = now - 7 * DAY_MS;
  await env.DB.batch([
    env.DB.prepare("DELETE FROM opens WHERE message_id IN (SELECT id FROM messages WHERE sent_at < ?1)").bind(cutoff),
    env.DB.prepare("DELETE FROM clicks WHERE message_id IN (SELECT id FROM messages WHERE sent_at < ?1)").bind(cutoff),
    env.DB.prepare("DELETE FROM messages WHERE sent_at < ?1").bind(cutoff),
    // Belt and braces: events older than retention even if their message row is newer.
    env.DB.prepare("DELETE FROM opens WHERE opened_at < ?1").bind(cutoff),
    env.DB.prepare("DELETE FROM clicks WHERE clicked_at < ?1").bind(cutoff),
    // Individual copies that were never sent, and mobile drafts that never got a recipient.
    env.DB.prepare("DELETE FROM messages WHERE state = 'draft' AND created_at < ?1").bind(draftCutoff),
    env.DB.prepare("DELETE FROM messages WHERE source = 'mobile-compose' AND recipients = '[]' AND created_at < ?1").bind(draftCutoff),
    env.DB.prepare("DELETE FROM sender_fingerprints WHERE last_seen < ?1").bind(fpCutoff),
    env.DB.prepare("DELETE FROM sessions WHERE expires_at < ?1").bind(Date.now()),
    env.DB.prepare("DELETE FROM push_subscriptions WHERE fail_count >= 10"),
    env.DB.prepare("DELETE FROM diag WHERE created_at < ?1").bind(now - 7 * DAY_MS),
  ]);
}

// ---------------------------------------------------------------- team activity (admin)

interface TeamRow { id: string; name: string; email: string | null; role: string; last_seen: number | null; sent: number; opened: number; clicked: number; last_sent_at: number | null }

async function teamActivity(env: Env, now: number, days: number) {
  const since = now - days * DAY_MS;
  const mine = `m.user_id = u.id AND ${VISIBLE} AND m.sent_at >= ?1`;
  const rows = await env.DB.prepare(
    `SELECT u.id, u.name, u.email, u.role, u.last_seen,
            (SELECT COUNT(*) FROM messages m WHERE ${mine}) AS sent,
            (SELECT COUNT(*) FROM messages m WHERE ${mine}
               AND EXISTS (SELECT 1 FROM opens o WHERE o.message_id = m.id AND o.classification = 'human')) AS opened,
            (SELECT COUNT(*) FROM messages m WHERE ${mine}
               AND EXISTS (SELECT 1 FROM clicks c WHERE c.message_id = m.id AND c.classification = 'human')) AS clicked,
            (SELECT MAX(m.sent_at) FROM messages m WHERE m.user_id = u.id AND ${VISIBLE}) AS last_sent_at
     FROM users u ORDER BY sent DESC, u.created_at`,
  )
    .bind(since)
    .all<TeamRow>();
  const people = (rows.results ?? []).map((r) => ({
    id: r.id, name: r.name, email: r.email, role: r.role, lastSeen: r.last_seen,
    sent: r.sent, opened: r.opened, clicked: r.clicked, lastSentAt: r.last_sent_at,
  }));
  const sum = (k: "sent" | "opened" | "clicked") => people.reduce((n, p) => n + p[k], 0);
  return { days, since, totals: { people: people.length, active: people.filter((p) => p.sent > 0).length, sent: sum("sent"), opened: sum("opened"), clicked: sum("clicked") }, people };
}

// ---------------------------------------------------------------- authenticated API

/** Lets the Claude connector call the same API the add-in uses, as a given user, without HTTP. */
export function apiFor(env: Env, ctx: ExecutionContext, user: User, origin: string, now = Date.now()): ApiCall {
  return async (method, path, body) => {
    const url = new URL(origin + path);
    const req = new Request(url, {
      method,
      headers: { "Content-Type": "application/json" },
      body: body === undefined ? undefined : JSON.stringify(body),
    });
    const res = await handleApi(req, env, ctx, user, url, now);
    let data: unknown = null;
    try {
      data = await res.json();
    } catch {
      /* no body */
    }
    return { status: res.status, data };
  };
}

export async function handleApi(req: Request, env: Env, ctx: ExecutionContext, user: User, url: URL, now: number): Promise<Response> {
  const seg = url.pathname.split("/").filter(Boolean);
  const [root, a, b] = seg;
  const m = req.method;

  if (root === "me" && seg.length === 1) {
    const res = await handleMe(req, env, user);
    if (!res.ok) return res;
    // Tell the client which origins carry its pixels (backend + any custom tracking domains).
    return json({ ...((await res.json()) as object), trackingOrigins: allTrackingOrigins(env, url.origin) });
  }
  // Apps (Claude) this person has connected: list them, disconnect one.
  if (root === "me" && a === "connectors") {
    if (seg.length === 2 && m === "GET") return json({ connectors: await listConnectors(env, user.id) });
    if (seg.length === 3 && m === "DELETE") return (await revokeConnector(env, user.id, b)) ? json({ ok: true }) : json({ error: "not_found" }, 404);
    return json({ error: "method_not_allowed" }, 405);
  }
  if (root === "users" && seg.length <= 3) {
    const res = await handleUsers(req, env, user, a, b);
    // Removing a person, or replacing their key, also disconnects the apps they connected.
    if (res.ok && a && ((m === "DELETE" && !b) || (m === "POST" && b === "rotate-key"))) await revokeAllConnectors(env, a);
    return res;
  }

  if (root === "messages") {
    if (seg.length === 1 && m === "POST") return registerMessage(req, env, user, url, now);
    if (seg.length === 1 && m === "GET") return listMessages(env, user, url);
    if (seg.length === 2 && a === "batch" && m === "POST") return registerBatch(req, env, user, url, now);
    if (seg.length === 2 && m === "PATCH") return updateMessage(req, env, user, a);
    if (seg.length === 2 && m === "DELETE") {
      return (await deleteMessage(env, user.id, a)) ? json({ ok: true }) : json({ error: "not_found" }, 404);
    }
    if (seg.length === 2 && m === "GET") {
      const found = await loadMessages(env, "m.user_id = ?1 AND m.id = ?2", [user.id, a], 1);
      return found.length ? json(found[0]) : json({ error: "not_found" }, 404);
    }
    return json({ error: "method_not_allowed" }, 405);
  }

  if (root === "deals" && m === "GET") {
    if (seg.length === 1) return listDeals(env, user);
    if (seg.length === 2) {
      const tag = safeDecode(a);
      return tag === null ? json({ error: "invalid_tag" }, 400) : dealDetail(env, user, tag, now);
    }
  }

  if (root === "digest" && seg.length === 1 && m === "GET") {
    const hours = Math.min(Math.max(Math.floor(num(url.searchParams.get("hours"), 24)), 1), 24 * 14);
    return json(await buildDigest(env, user.id, now, hours));
  }

  // Admin: how much each person uses the tracker. Totals only, never subjects or recipients.
  if (root === "team" && seg.length === 1 && m === "GET") {
    if (user.role !== "admin") return json({ error: "forbidden", detail: "Admin only" }, 403);
    const days = Math.min(Math.max(Math.floor(num(url.searchParams.get("days"), 30)), 1), 365);
    return json(await teamActivity(env, now, days));
  }

  if (root === "signatures" && seg.length === 2) return handleSignature(req, env, user, a, now);
  if (root === "push" && seg.length === 2) return handlePush(req, env, user, a, now);

  // Add-in diagnostics (steps reached by event handlers). Kept 7 days.
  if (root === "diag" && seg.length === 1) {
    if (m !== "POST") return json({ error: "method_not_allowed" }, 405);
    const body = (await req.text()).slice(0, 8000);
    const ua = req.headers.get("User-Agent");
    await env.DB.prepare("INSERT INTO diag (created_at, user_agent, body) VALUES (?1, ?2, ?3)")
      .bind(now, ua?.slice(0, 512) ?? null, body)
      .run();
    return new Response(null, { status: 204 });
  }

  return json({ error: "not_found" }, 404);
}

const API_ROOTS = new Set(["me", "users", "messages", "deals", "digest", "team", "signatures", "push", "diag"]);

const tracker = {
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

    // Sign-in: reachable without a key, from the add-in's origin only (CORS).
    // Claude connector: Claude sends the person's browser here; we park the request and show the approval page.
    if (path === "/authorize" && req.method === "GET") return connectorAuthorize(req, env);

    if (path === "/auth/config" || path === "/auth/microsoft" || path === "/auth/signout" || path === "/auth/connector") {
      const cors = corsHeaders(req, env);
      if (req.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
      let res: Response;
      try {
        if (path === "/auth/config") res = req.method === "GET" ? handleAuthConfig(env) : json({ error: "method_not_allowed" }, 405);
        else if (path === "/auth/signout") res = req.method === "POST" ? await handleSignOut(req, env) : json({ error: "method_not_allowed" }, 405);
        else if (path === "/auth/connector") res = await connectorApproval(req, env, req.method === "POST" ? await authenticate(req, env, ctx) : null);
        else res = await handleMicrosoftSignIn(req, env, await authenticate(req, env, ctx), now);
      } catch (e) {
        console.error("auth error", e);
        res = json({ error: "internal_error" }, 500);
      }
      const out = new Response(res.body, res);
      for (const [k, v] of Object.entries(cors)) out.headers.set(k, v);
      return out;
    }

    if (API_ROOTS.has(path.split("/")[1] ?? "")) {
      const cors = corsHeaders(req, env);
      if (req.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
      const user = await authenticate(req, env, ctx);
      if (!user) return json({ error: "unauthorized" }, 401, cors);
      // On writes, record the caller's IP/UA *before* responding: the add-in inserts the pixel
      // right after and the sender's own client may fetch it immediately.
      const fpWrite = recordSenderFingerprint(env, req, user.id, now).catch((e) => console.error("fingerprint failed", e));
      if (req.method === "GET") ctx.waitUntil(fpWrite);
      else await fpWrite;

      let res: Response;
      try {
        res = await handleApi(req, env, ctx, user, url, now);
      } catch (e) {
        console.error("api error", e);
        res = json({ error: "internal_error" }, 500);
      }
      const out = new Response(res.body, res);
      for (const [k, v] of Object.entries(cors)) out.headers.set(k, v);
      return out;
    }

    return new Response("Not found", { status: 404 });
  },

  async scheduled(event: ScheduledController, env: Env, ctx: ExecutionContext): Promise<void> {
    // Hourly: digests. Daily (03:17 UTC): purge.
    ctx.waitUntil(runDigests(env).catch((e) => console.error("digest failed", e)));
    if (event.cron.startsWith("17 3")) ctx.waitUntil(purgeOld(env));
  },
} satisfies ExportedHandler<Env>;

// The Claude connector (/mcp and its sign-in handshake) wraps the tracker when it is configured.
export default {
  fetch(req: Request, env: Env, ctx: ExecutionContext): Promise<Response> {
    const provider = connectorProvider(env, mcpHandler, tracker);
    return provider ? provider.fetch(req, env, ctx) : tracker.fetch(req, env, ctx);
  },
  scheduled: tracker.scheduled,
} satisfies ExportedHandler<Env>;
