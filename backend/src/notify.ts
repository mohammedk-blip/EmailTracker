/** Alerts (first human open / click) and the daily digest, delivered by Web Push and optional webhook. */
import { getUser, type User } from "./auth";
import { loadMessages, VISIBLE, type ShapedMessage } from "./messages";
import { DAY_MS, type Env } from "./util";
import { http, sendPush, type PushSubscriptionRow } from "./webpush";

export interface Notice {
  kind: "open" | "click" | "digest" | "test";
  title: string;
  body: string;
  /** Appended to the dashboard URL, e.g. "#digest". */
  path?: string;
  /** Notifications with the same tag replace each other. */
  tag?: string;
  data?: Record<string, unknown>;
}

export interface NotifyResult {
  push: { endpointHost: string; status: number | string }[];
  webhook: number | string | null;
}

export async function notifyUser(env: Env, user: User, n: Notice): Promise<NotifyResult> {
  const out: NotifyResult = { push: [], webhook: null };
  const subs = await env.DB.prepare("SELECT endpoint, p256dh, auth, origin FROM push_subscriptions WHERE user_id = ?1")
    .bind(user.id)
    .all<PushSubscriptionRow>();
  const subject = user.email ? `mailto:${user.email}` : "https://email-tracker.invalid";
  for (const s of subs.results ?? []) {
    const host = new URL(s.endpoint).hostname;
    try {
      const url = `${s.origin ?? ""}/dashboard.html${n.path ?? ""}`;
      const status = await sendPush(env, s, { title: n.title, body: n.body, url, tag: n.tag ?? n.kind }, subject);
      out.push.push({ endpointHost: host, status });
      if (status === 404 || status === 410) {
        await env.DB.prepare("DELETE FROM push_subscriptions WHERE endpoint = ?1").bind(s.endpoint).run();
      } else if (status >= 200 && status < 300) {
        await env.DB.prepare("UPDATE push_subscriptions SET last_ok = ?1, fail_count = 0 WHERE endpoint = ?2").bind(Date.now(), s.endpoint).run();
      } else {
        await env.DB.prepare("UPDATE push_subscriptions SET fail_count = fail_count + 1 WHERE endpoint = ?1").bind(s.endpoint).run();
      }
    } catch (e) {
      out.push.push({ endpointHost: host, status: e instanceof Error ? e.message : String(e) });
    }
  }
  if (user.settings.webhookUrl) {
    try {
      const res = await http.fetch(user.settings.webhookUrl, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        redirect: "manual", // never follow a webhook's redirect to another host
        // "text" is what Slack-style incoming webhooks display; the rest is for automation tools.
        body: JSON.stringify({ text: `*${n.title}*\n${n.body}`, title: n.title, body: n.body, kind: n.kind, ...(n.data ?? {}) }),
      });
      out.webhook = res.status;
    } catch (e) {
      out.webhook = e instanceof Error ? e.message : String(e);
    }
  }
  return out;
}

function ago(ms: number): string {
  const m = Math.round(ms / 60000);
  if (m < 1) return "under a minute";
  if (m < 60) return `${m} min`;
  const h = Math.round(m / 60);
  if (h < 48) return `${h} h`;
  return `${Math.round(h / 24)} days`;
}

interface AlertMessage {
  id: string;
  user_id: string;
  subject: string;
  recipients: string;
  sent_at: number;
}

function who(recipientsJson: string): string {
  let r: string[] = [];
  try {
    r = JSON.parse(recipientsJson) as string[];
  } catch {
    /* ignore */
  }
  return r.length === 1 ? r[0] : r.length > 1 ? `One of ${r.length} recipients` : "A recipient";
}

/** Sends at most one "opened" alert per message (the first human open). */
export async function alertFirstOpen(
  env: Env,
  msg: AlertMessage,
  ev: { at: number; confidence: string; reason: string | null; country: string | null; network: string | null },
): Promise<void> {
  const claim = await env.DB.prepare("UPDATE messages SET alerted_open_at = ?1 WHERE id = ?2 AND alerted_open_at IS NULL")
    .bind(ev.at, msg.id)
    .run();
  if (!claim.meta.changes) return;
  const user = await getUser(env, msg.user_id);
  if (!user || !user.settings.alertOnOpen) return;
  const via = ev.reason === "google_image_proxy" ? " (via Gmail, location hidden)" : ev.reason === "yahoo_image_proxy" ? " (via Yahoo Mail)" : "";
  const where = !via && (ev.country || ev.network) ? ` · ${[ev.country, ev.network].filter(Boolean).join(", ")}` : "";
  await notifyUser(env, user, {
    kind: "open",
    title: `Opened: ${msg.subject || "(no subject)"}`,
    body: `${who(msg.recipients)} opened it ${ago(ev.at - msg.sent_at)} after you sent it${via}${where}`,
    path: `#m=${msg.id}`,
    tag: `open-${msg.id}`,
    data: { messageId: msg.id, subject: msg.subject, confidence: ev.confidence },
  });
}

/** Sends at most one "clicked" alert per message (the first human click). */
export async function alertFirstClick(env: Env, msg: AlertMessage, ev: { at: number; url: string }): Promise<void> {
  const claim = await env.DB.prepare("UPDATE messages SET alerted_click_at = ?1 WHERE id = ?2 AND alerted_click_at IS NULL")
    .bind(ev.at, msg.id)
    .run();
  if (!claim.meta.changes) return;
  const user = await getUser(env, msg.user_id);
  if (!user || !user.settings.alertOnClick) return;
  let target = ev.url;
  try {
    const u = new URL(ev.url);
    target = u.hostname + (u.pathname.length > 1 ? u.pathname : "");
  } catch {
    /* keep raw */
  }
  await notifyUser(env, user, {
    kind: "click",
    title: `Link clicked: ${msg.subject || "(no subject)"}`,
    body: `${who(msg.recipients)} clicked ${target.slice(0, 80)}`,
    path: `#m=${msg.id}`,
    tag: `click-${msg.id}`,
    data: { messageId: msg.id, subject: msg.subject, url: ev.url },
  });
}

// ---------------------------------------------------------------- digest

/** An engaged reader counts as gone quiet after this many days without an open or click. */
export const QUIET_AFTER_DAYS = 2;

export interface Digest {
  since: number;
  until: number;
  sent: number;
  /** Exact totals; the lists below are capped (50 / 50 / 20). */
  counts: { opened: number; clicked: number; needsFollowUp: number; quiet: number };
  opened: ShapedMessage[];
  clicked: ShapedMessage[];
  /** Sent 3-14 days ago with no human open or click. */
  needsFollowUp: ShapedMessage[];
  /**
   * Read with interest, then silence: sent in the last 14 days, opened by a person at least twice or
   * clicked, and nothing from them for 2 days. Replies are not detected, so the sender ticks these off.
   */
  quiet: ShapedMessage[];
}

export async function buildDigest(env: Env, userId: string, now: number, hours = 24): Promise<Digest> {
  const since = now - hours * 3_600_000;
  const base = `m.user_id = ?1 AND ${VISIBLE}`;
  const OPENED = `${base} AND m.id IN (SELECT message_id FROM opens WHERE classification = 'human' AND opened_at >= ?2)`;
  const CLICKED = `${base} AND m.id IN (SELECT message_id FROM clicks WHERE classification = 'human' AND clicked_at >= ?2)`;
  const FOLLOW = `${base} AND m.follow_up_done_at IS NULL AND m.sent_at BETWEEN ?2 AND ?3
       AND NOT EXISTS (SELECT 1 FROM opens o WHERE o.message_id = m.id AND o.classification = 'human')
       AND NOT EXISTS (SELECT 1 FROM clicks c WHERE c.message_id = m.id AND c.classification = 'human')`;
  const followBinds = [userId, now - 14 * DAY_MS, now - 3 * DAY_MS];
  const QUIET = `${base} AND m.follow_up_done_at IS NULL AND m.sent_at >= ?2
       AND ((SELECT COUNT(*) FROM opens o WHERE o.message_id = m.id AND o.classification = 'human') >= 2
            OR EXISTS (SELECT 1 FROM clicks c WHERE c.message_id = m.id AND c.classification = 'human'))
       AND NOT EXISTS (SELECT 1 FROM opens o WHERE o.message_id = m.id AND o.classification = 'human' AND o.opened_at > ?3)
       AND NOT EXISTS (SELECT 1 FROM clicks c WHERE c.message_id = m.id AND c.classification = 'human' AND c.clicked_at > ?3)`;
  const quietBinds = [userId, now - 14 * DAY_MS, now - QUIET_AFTER_DAYS * DAY_MS];
  const count = async (where: string, binds: unknown[]) =>
    (await env.DB.prepare(`SELECT COUNT(*) AS n FROM messages m WHERE ${where}`).bind(...binds).first<{ n: number }>())?.n ?? 0;
  const [sent, nOpened, nClicked, nFollow, nQuiet, opened, clicked, needsFollowUp, quiet] = await Promise.all([
    count(`${base} AND m.sent_at >= ?2`, [userId, since]),
    count(OPENED, [userId, since]),
    count(CLICKED, [userId, since]),
    count(FOLLOW, followBinds),
    count(QUIET, quietBinds),
    loadMessages(env, OPENED, [userId, since], 50),
    loadMessages(env, CLICKED, [userId, since], 50),
    loadMessages(env, FOLLOW, followBinds, 20),
    loadMessages(env, QUIET, quietBinds, 20),
  ]);
  return { since, until: now, sent, counts: { opened: nOpened, clicked: nClicked, needsFollowUp: nFollow, quiet: nQuiet }, opened, clicked, needsFollowUp, quiet };
}

export function digestNotice(d: Digest): Notice {
  const line = (m: ShapedMessage) => `• ${m.subject || "(no subject)"} → ${m.recipients.slice(0, 2).join(", ") || "?"}${m.recipients.length > 2 ? ` +${m.recipients.length - 2}` : ""}`;
  const parts = [`${d.sent} sent`, `${d.counts.opened} opened`, `${d.counts.clicked} clicked`];
  if (d.counts.needsFollowUp) parts.push(`${d.counts.needsFollowUp} need follow-up`);
  if (d.counts.quiet) parts.push(`${d.counts.quiet} read, then quiet`);
  const sections: string[] = [];
  if (d.clicked.length) sections.push(`Clicked:\n${d.clicked.slice(0, 10).map(line).join("\n")}`);
  if (d.opened.length) sections.push(`Opened:\n${d.opened.slice(0, 10).map(line).join("\n")}`);
  if (d.quiet.length) sections.push(`Read, then quiet for ${QUIET_AFTER_DAYS}+ days:\n${d.quiet.slice(0, 10).map(line).join("\n")}`);
  if (d.needsFollowUp.length) sections.push(`No open after 3+ days:\n${d.needsFollowUp.slice(0, 10).map(line).join("\n")}`);
  return {
    kind: "digest",
    title: "Email Tracker: last 24 hours",
    body: parts.join(" · "),
    path: "#digest",
    tag: "digest",
    data: { details: sections.join("\n\n"), sent: d.sent, ...d.counts },
  };
}

/** Local date and hour in a time zone. */
export function localDayHour(now: number, timeZone: string): { day: string; hour: number } {
  const parts = new Intl.DateTimeFormat("en-CA", {
    timeZone, year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", hourCycle: "h23",
  }).formatToParts(new Date(now));
  const get = (t: string) => parts.find((p) => p.type === t)?.value ?? "";
  return { day: `${get("year")}-${get("month")}-${get("day")}`, hour: Number(get("hour")) };
}

/** Runs hourly: sends each user's digest once per local day, at or shortly after their chosen hour. */
export async function runDigests(env: Env, now = Date.now()): Promise<number> {
  const rows = await env.DB.prepare("SELECT id FROM users WHERE settings LIKE '%\"digestEnabled\":true%'").all<{ id: string }>();
  let sentCount = 0;
  for (const r of rows.results ?? []) {
    const user = await getUser(env, r.id);
    if (!user || !user.settings.digestEnabled) continue;
    const { day, hour } = localDayHour(now, user.settings.timezone);
    // A 3-hour window tolerates a missed cron run without sending at odd times.
    if (hour < user.settings.digestHour || hour >= user.settings.digestHour + 3) continue;
    const claim = await env.DB.prepare(
      "UPDATE users SET last_digest_day = ?1 WHERE id = ?2 AND (last_digest_day IS NULL OR last_digest_day <> ?1)",
    )
      .bind(day, user.id)
      .run();
    if (!claim.meta.changes) continue;
    const d = await buildDigest(env, user.id, now);
    // Nothing happened and nothing is pending: skip rather than send an empty digest.
    if (!d.sent && !d.opened.length && !d.clicked.length && !d.needsFollowUp.length && !d.quiet.length) continue;
    await notifyUser(env, user, digestNotice(d));
    sentCount++;
  }
  return sentCount;
}
