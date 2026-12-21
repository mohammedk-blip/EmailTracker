import { DAY_MS, EMAIL_RE, HOUR_MS, json, randomHex, readJson, sha256Hex, timingSafeEqual, type Env } from "./util";

export interface UserSettings {
  /** Email addresses or domains that must never be tracked (e.g. "counsel@lawfirm.com", "regulator.gov"). */
  neverTrack: string[];
  /** Also track emails that go only to colleagues (addresses on the organisation's own domains). Off by default. */
  trackInternal: boolean;
  alertOnOpen: boolean;
  alertOnClick: boolean;
  /** Optional https webhook that receives alerts and digests as JSON ({ text, title, ... }). */
  webhookUrl: string;
  digestEnabled: boolean;
  /** Local hour (0-23) at which the daily digest is sent. */
  digestHour: number;
  /** IANA time zone, e.g. "America/New_York". */
  timezone: string;
}

export const DEFAULT_USER_SETTINGS: UserSettings = {
  neverTrack: [],
  trackInternal: false,
  alertOnOpen: true,
  alertOnClick: true,
  webhookUrl: "",
  digestEnabled: false,
  digestHour: 8,
  timezone: "America/New_York",
};

export interface User {
  id: string;
  name: string;
  email: string | null;
  role: "admin" | "member";
  settings: UserSettings;
  lastDigestDay: string | null;
}

interface UserRow {
  id: string;
  name: string;
  email: string | null;
  role: string;
  settings: string;
  created_at: number;
  last_seen: number | null;
  last_digest_day: string | null;
}

export function parseSettings(raw: string | null | undefined): UserSettings {
  try {
    return sanitizeSettings({ ...DEFAULT_USER_SETTINGS, ...(JSON.parse(raw || "{}") as Partial<UserSettings>) });
  } catch {
    return { ...DEFAULT_USER_SETTINGS };
  }
}

function isTimeZone(tz: string): boolean {
  try {
    new Intl.DateTimeFormat("en-US", { timeZone: tz });
    return true;
  } catch {
    return false;
  }
}

export function sanitizeSettings(s: Partial<UserSettings>): UserSettings {
  const d = DEFAULT_USER_SETTINGS;
  const never = Array.isArray(s.neverTrack) ? s.neverTrack : [];
  const hook = typeof s.webhookUrl === "string" ? s.webhookUrl.trim() : "";
  return {
    neverTrack: [
      ...new Set(
        never
          .filter((x): x is string => typeof x === "string")
          .map((x) => x.trim().toLowerCase().replace(/^@/, ""))
          .filter((x) => x.length > 2 && x.length <= 320 && /^[^\s,;]+\.[^\s,;]+$/.test(x)),
      ),
    ].slice(0, 500),
    trackInternal: typeof s.trackInternal === "boolean" ? s.trackInternal : d.trackInternal,
    alertOnOpen: typeof s.alertOnOpen === "boolean" ? s.alertOnOpen : d.alertOnOpen,
    alertOnClick: typeof s.alertOnClick === "boolean" ? s.alertOnClick : d.alertOnClick,
    webhookUrl: /^https:\/\/[^\s]{4,2000}$/.test(hook) ? hook : "",
    digestEnabled: typeof s.digestEnabled === "boolean" ? s.digestEnabled : d.digestEnabled,
    digestHour: Number.isInteger(s.digestHour) && s.digestHour! >= 0 && s.digestHour! <= 23 ? s.digestHour! : d.digestHour,
    timezone: typeof s.timezone === "string" && isTimeZone(s.timezone) ? s.timezone : d.timezone,
  };
}

/**
 * Recipients on the organisation's own domains (colleagues). An email that goes only to colleagues
 * is not tracked unless the sender switched "track colleagues" on; a domain also matches its subdomains.
 */
export function internalRecipients(domains: string[], recipients: string[]): string[] {
  if (!domains.length) return [];
  return recipients.filter((r) => {
    const domain = r.trim().toLowerCase().split("@")[1] ?? "";
    return domains.some((d) => domain === d || domain.endsWith("." + d));
  });
}

/** Entries are full addresses or domains; a domain also matches its subdomains. */
export function neverTrackMatches(list: string[], recipients: string[]): string[] {
  if (!list.length) return [];
  return recipients.filter((r) => {
    const email = r.trim().toLowerCase();
    const domain = email.split("@")[1] ?? "";
    return list.some((e) => (e.includes("@") ? e === email : domain === e || domain.endsWith("." + e)));
  });
}

function toUser(r: UserRow): User {
  return {
    id: r.id,
    name: r.name,
    email: r.email,
    role: r.role === "admin" ? "admin" : "member",
    settings: parseSettings(r.settings),
    lastDigestDay: r.last_digest_day,
  };
}

export async function getUser(env: Env, id: string): Promise<User | null> {
  const r = await env.DB.prepare("SELECT * FROM users WHERE id = ?1").bind(id).first<UserRow>();
  return r ? toUser(r) : null;
}

/** Bearer key -> user. The API_KEY secret is the built-in owner/admin account. */
export async function authenticate(req: Request, env: Env, ctx?: ExecutionContext): Promise<User | null> {
  const m = /^Bearer\s+(.+)$/i.exec(req.headers.get("Authorization") ?? "");
  if (!m) return null;
  const key = m[1].trim();
  let row: UserRow | null;
  if (env.API_KEY && timingSafeEqual(key, env.API_KEY)) {
    row = await env.DB.prepare("SELECT * FROM users WHERE id = 'owner'").first<UserRow>();
    if (!row) {
      await env.DB.prepare("INSERT OR IGNORE INTO users (id, name, role, created_at) VALUES ('owner', 'Owner', 'admin', ?1)")
        .bind(Date.now())
        .run();
      row = await env.DB.prepare("SELECT * FROM users WHERE id = 'owner'").first<UserRow>();
    }
  } else if (key.startsWith(SESSION_PREFIX)) {
    // A session from "Sign in with Microsoft".
    const hash = await sha256Hex(key);
    const now = Date.now();
    const sess = await env.DB.prepare("SELECT user_id, last_seen, expires_at FROM sessions WHERE token_hash = ?1")
      .bind(hash)
      .first<{ user_id: string; last_seen: number; expires_at: number }>();
    if (!sess || sess.expires_at < now) return null;
    row = await env.DB.prepare("SELECT * FROM users WHERE id = ?1").bind(sess.user_id).first<UserRow>();
    if (row && now - sess.last_seen > DAY_MS) {
      // Sliding expiry: a session in regular use never runs out.
      const p = env.DB.prepare("UPDATE sessions SET last_seen = ?1, expires_at = ?2 WHERE token_hash = ?3").bind(now, now + SESSION_DAYS * DAY_MS, hash).run();
      if (ctx) ctx.waitUntil(p.catch(() => undefined));
      else await p.catch(() => undefined);
    }
  } else {
    if (key.length < 24) return null;
    row = await env.DB.prepare("SELECT * FROM users WHERE key_hash = ?1").bind(await sha256Hex(key)).first<UserRow>();
  }
  if (!row) return null;
  const now = Date.now();
  if (!row.last_seen || now - row.last_seen > HOUR_MS) {
    const p = env.DB.prepare("UPDATE users SET last_seen = ?1 WHERE id = ?2").bind(now, row.id).run();
    if (ctx) ctx.waitUntil(p.catch(() => undefined));
    else await p.catch(() => undefined);
  }
  return toUser(row);
}

export const newApiKey = () => `etk_${randomHex(32)}`;

const SESSION_PREFIX = "ets_";
/** A session unused for this long stops working. */
export const SESSION_DAYS = 180;

/** Creates a session for a user and returns its token (shown once; only the hash is stored). */
export async function newSession(env: Env, userId: string, label: string, now = Date.now()): Promise<string> {
  const token = `${SESSION_PREFIX}${randomHex(32)}`;
  await env.DB.prepare("INSERT INTO sessions (token_hash, user_id, label, created_at, last_seen, expires_at) VALUES (?1, ?2, ?3, ?4, ?4, ?5)")
    .bind(await sha256Hex(token), userId, label, now, now + SESSION_DAYS * DAY_MS)
    .run();
  return token;
}

/** POST /auth/signout: ends the session the request was made with (keys are not affected). */
export async function handleSignOut(req: Request, env: Env): Promise<Response> {
  const m = /^Bearer\s+(.+)$/i.exec(req.headers.get("Authorization") ?? "");
  const key = m?.[1].trim() ?? "";
  if (key.startsWith(SESSION_PREFIX)) await env.DB.prepare("DELETE FROM sessions WHERE token_hash = ?1").bind(await sha256Hex(key)).run();
  return json({ ok: true });
}

export function publicUser(u: User) {
  return { id: u.id, name: u.name, email: u.email, role: u.role, settings: u.settings };
}

/** GET /me, PATCH /me */
export async function handleMe(req: Request, env: Env, user: User): Promise<Response> {
  if (req.method === "GET") return json(publicUser(user));
  if (req.method !== "PATCH") return json({ error: "method_not_allowed" }, 405);
  const body = await readJson<{ name?: unknown; email?: unknown; settings?: Partial<UserSettings> }>(req);
  if (!body) return json({ error: "invalid_json" }, 400);
  const name = typeof body.name === "string" ? body.name.trim().slice(0, 120) : user.name;
  let email = user.email;
  if (body.email !== undefined) {
    if (body.email === null || body.email === "") email = null;
    else if (typeof body.email === "string" && EMAIL_RE.test(body.email.trim())) email = body.email.trim().toLowerCase();
    else return json({ error: "invalid_email" }, 400);
  }
  if (body.settings?.webhookUrl && !/^https:\/\//.test(String(body.settings.webhookUrl).trim())) {
    return json({ error: "invalid_webhook", detail: "Webhook URL must start with https://" }, 400);
  }
  const settings = body.settings ? sanitizeSettings({ ...user.settings, ...body.settings }) : user.settings;
  await env.DB.prepare("UPDATE users SET name = ?1, email = ?2, settings = ?3 WHERE id = ?4")
    .bind(name, email, JSON.stringify(settings), user.id)
    .run();
  return json(publicUser({ ...user, name, email, settings }));
}

/** Admin: GET/POST /users, DELETE /users/:id, POST /users/:id/rotate-key */
export async function handleUsers(req: Request, env: Env, user: User, sub: string | undefined, action: string | undefined): Promise<Response> {
  if (user.role !== "admin") return json({ error: "forbidden", detail: "Admin only" }, 403);
  const now = Date.now();

  if (!sub && req.method === "GET") {
    const rows = await env.DB.prepare(
      `SELECT u.id, u.name, u.email, u.role, u.created_at, u.last_seen,
              (SELECT COUNT(*) FROM messages m WHERE m.user_id = u.id AND m.state = 'sent') AS messages,
              (SELECT group_concat(i.email, ', ') FROM identities i WHERE i.user_id = u.id) AS microsoft
       FROM users u ORDER BY u.created_at`,
    ).all<{ id: string; name: string; email: string | null; role: string; created_at: number; last_seen: number | null; messages: number; microsoft: string | null }>();
    return json({
      users: (rows.results ?? []).map((r) => ({
        id: r.id, name: r.name, email: r.email, role: r.role, createdAt: r.created_at, lastSeen: r.last_seen, messages: r.messages,
        microsoft: r.microsoft ? r.microsoft.split(", ") : [],
      })),
    });
  }

  if (!sub && req.method === "POST") {
    const body = await readJson<{ name?: unknown; email?: unknown; role?: unknown }>(req);
    if (!body) return json({ error: "invalid_json" }, 400);
    const name = typeof body.name === "string" ? body.name.trim().slice(0, 120) : "";
    if (!name) return json({ error: "name_required" }, 400);
    const email = typeof body.email === "string" && EMAIL_RE.test(body.email.trim()) ? body.email.trim().toLowerCase() : null;
    const role = body.role === "admin" ? "admin" : "member";
    const id = `u_${randomHex(8)}`;
    const key = newApiKey();
    // `invite_email` is what "Sign in with Microsoft" matches on. Only this admin route sets it.
    if (email && (await env.DB.prepare("SELECT 1 FROM users WHERE lower(invite_email) = ?1").bind(email).first())) {
      return json({ error: "already_invited", detail: "Someone was already added with that email address." }, 409);
    }
    await env.DB.prepare("INSERT INTO users (id, name, email, invite_email, role, key_hash, created_at) VALUES (?1, ?2, ?3, ?3, ?4, ?5, ?6)")
      .bind(id, name, email, role, await sha256Hex(key), now)
      .run();
    // The key is shown once; only its hash is stored.
    return json({ user: { id, name, email, role, createdAt: now }, apiKey: key }, 201);
  }

  if (sub && action === "rotate-key" && req.method === "POST") {
    if (sub === "owner") return json({ error: "owner_key_is_a_secret", detail: "Change the owner key with `wrangler secret put API_KEY`." }, 400);
    const key = newApiKey();
    const r = await env.DB.prepare("UPDATE users SET key_hash = ?1 WHERE id = ?2").bind(await sha256Hex(key), sub).run();
    // A new key is issued when the old one may have leaked: end the person's sign-ins too.
    await env.DB.prepare("DELETE FROM sessions WHERE user_id = ?1").bind(sub).run();
    return r.meta.changes ? json({ apiKey: key }) : json({ error: "not_found" }, 404);
  }

  if (sub && !action && req.method === "PATCH") {
    const body = await readJson<{ role?: unknown }>(req);
    if (!body || (body.role !== "admin" && body.role !== "member")) return json({ error: "invalid_role" }, 400);
    if (sub === "owner" || sub === user.id) return json({ error: "cannot_change_this_user" }, 400);
    const r = await env.DB.prepare("UPDATE users SET role = ?1 WHERE id = ?2").bind(body.role, sub).run();
    return r.meta.changes ? json({ ok: true, role: body.role }) : json({ error: "not_found" }, 404);
  }

  if (sub && !action && req.method === "DELETE") {
    if (sub === "owner" || sub === user.id) return json({ error: "cannot_delete_this_user" }, 400);
    const exists = await env.DB.prepare("SELECT 1 FROM users WHERE id = ?1").bind(sub).first();
    if (!exists) return json({ error: "not_found" }, 404);
    await env.DB.batch([
      env.DB.prepare("DELETE FROM opens WHERE message_id IN (SELECT id FROM messages WHERE user_id = ?1)").bind(sub),
      env.DB.prepare("DELETE FROM clicks WHERE message_id IN (SELECT id FROM messages WHERE user_id = ?1)").bind(sub),
      env.DB.prepare("DELETE FROM messages WHERE user_id = ?1").bind(sub),
      env.DB.prepare("DELETE FROM signatures WHERE user_id = ?1").bind(sub),
      env.DB.prepare("DELETE FROM sender_fingerprints WHERE user_id = ?1").bind(sub),
      env.DB.prepare("DELETE FROM push_subscriptions WHERE user_id = ?1").bind(sub),
      env.DB.prepare("DELETE FROM sessions WHERE user_id = ?1").bind(sub),
      env.DB.prepare("DELETE FROM identities WHERE user_id = ?1").bind(sub),
      env.DB.prepare("DELETE FROM users WHERE id = ?1").bind(sub),
    ]);
    return json({ ok: true });
  }

  return json({ error: "method_not_allowed" }, 405);
}

export { DAY_MS };
