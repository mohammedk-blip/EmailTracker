import { DAY_MS, EMAIL_RE, HOUR_MS, json, randomHex, readJson, sha256Hex, timingSafeEqual, type Env } from "./util";

export interface UserSettings {
  /** Email addresses or domains that must never be tracked (e.g. "counsel@lawfirm.com", "regulator.gov"). */
  neverTrack: string[];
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
    alertOnOpen: typeof s.alertOnOpen === "boolean" ? s.alertOnOpen : d.alertOnOpen,
    alertOnClick: typeof s.alertOnClick === "boolean" ? s.alertOnClick : d.alertOnClick,
    webhookUrl: /^https:\/\/[^\s]{4,2000}$/.test(hook) ? hook : "",
    digestEnabled: typeof s.digestEnabled === "boolean" ? s.digestEnabled : d.digestEnabled,
    digestHour: Number.isInteger(s.digestHour) && s.digestHour! >= 0 && s.digestHour! <= 23 ? s.digestHour! : d.digestHour,
    timezone: typeof s.timezone === "string" && isTimeZone(s.timezone) ? s.timezone : d.timezone,
  };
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

function publicUser(u: User) {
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
              (SELECT COUNT(*) FROM messages m WHERE m.user_id = u.id AND m.state = 'sent') AS messages
       FROM users u ORDER BY u.created_at`,
    ).all<{ id: string; name: string; email: string | null; role: string; created_at: number; last_seen: number | null; messages: number }>();
    return json({
      users: (rows.results ?? []).map((r) => ({
        id: r.id, name: r.name, email: r.email, role: r.role, createdAt: r.created_at, lastSeen: r.last_seen, messages: r.messages,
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
    await env.DB.prepare("INSERT INTO users (id, name, email, role, key_hash, created_at) VALUES (?1, ?2, ?3, ?4, ?5, ?6)")
      .bind(id, name, email, role, await sha256Hex(key), now)
      .run();
    // The key is shown once; only its hash is stored.
    return json({ user: { id, name, email, role, createdAt: now }, apiKey: key }, 201);
  }

  if (sub && action === "rotate-key" && req.method === "POST") {
    if (sub === "owner") return json({ error: "owner_key_is_a_secret", detail: "Change the owner key with `wrangler secret put API_KEY`." }, 400);
    const key = newApiKey();
    const r = await env.DB.prepare("UPDATE users SET key_hash = ?1 WHERE id = ?2").bind(await sha256Hex(key), sub).run();
    return r.meta.changes ? json({ apiKey: key }) : json({ error: "not_found" }, 404);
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
      env.DB.prepare("DELETE FROM users WHERE id = ?1").bind(sub),
    ]);
    return json({ ok: true });
  }

  return json({ error: "method_not_allowed" }, 405);
}

export { DAY_MS };
