import type { MessageSummary } from "./engagement";
import type { Env } from "./util";

/** Rows shown in lists: sent mail, excluding abandoned mobile drafts that never got a recipient. */
export const VISIBLE = "m.state = 'sent' AND NOT (m.source = 'mobile-compose' AND m.recipients = '[]')";

interface MessageRow {
  id: string;
  subject: string;
  recipients: string;
  sender: string | null;
  sent_at: number;
  source: string;
  ignored_opens: number;
  tag: string | null;
  group_id: string | null;
  state: string;
  follow_up_done_at: number | null;
  opens_tracked: number;
}

interface EventRow {
  message_id: string;
  at: number;
  ip: string | null;
  user_agent: string | null;
  country: string | null;
  as_org: string | null;
  classification: "human" | "uncertain" | "automated";
  confidence: "high" | "medium" | "low" | "none";
  reason: string | null;
  url?: string;
}

export type Status = "clicked" | "opened" | "possibly_opened" | "automated_only" | "not_opened";

export interface ShapedEvent {
  at: number;
  ip: string | null;
  userAgent: string | null;
  country: string | null;
  network: string | null;
  classification: EventRow["classification"];
  confidence: EventRow["confidence"];
  reason: string | null;
  url?: string;
}

export interface ShapedMessage {
  id: string;
  subject: string;
  recipients: string[];
  sender: string | null;
  sentAt: number;
  source: string;
  tag: string | null;
  groupId: string | null;
  state: string;
  /** The sender ticked this email off the follow-up suggestions. */
  followUpDone: boolean;
  /** The email carries a tracking image, so opens can be detected (false for Claude sends without one). */
  opensTracked: boolean;
  status: Status;
  /** Best evidence that a person opened it: high | medium | low | none. */
  confidence: EventRow["confidence"];
  summary: MessageSummary;
  opens: ShapedEvent[];
  clicks: ShapedEvent[];
}

const shapeEvent = (e: EventRow): ShapedEvent => ({
  at: e.at,
  ip: e.ip,
  userAgent: e.user_agent,
  country: e.country,
  network: e.as_org,
  classification: e.classification,
  confidence: e.confidence,
  reason: e.reason,
  ...(e.url !== undefined ? { url: e.url } : {}),
});

const RANK = { none: 0, low: 1, medium: 2, high: 3 } as const;

function shape(r: MessageRow, o: EventRow[], c: EventRow[]): ShapedMessage {
  const humanOpens = o.filter((e) => e.classification === "human");
  const uncertainOpens = o.filter((e) => e.classification === "uncertain");
  const humanClicks = c.filter((e) => e.classification === "human");
  const real = [...humanOpens, ...uncertainOpens, ...humanClicks].map((e) => e.at);
  const status: Status = humanClicks.length
    ? "clicked"
    : humanOpens.length
      ? "opened"
      : uncertainOpens.length
        ? "possibly_opened"
        : o.length || c.length
          ? "automated_only"
          : "not_opened";
  const confidence = [...o, ...humanClicks].reduce<EventRow["confidence"]>(
    (best, e) => (RANK[e.confidence] > RANK[best] ? e.confidence : best),
    "none",
  );
  let recipients: string[] = [];
  try {
    recipients = JSON.parse(r.recipients) as string[];
  } catch {
    /* keep empty */
  }
  return {
    id: r.id,
    subject: r.subject,
    recipients,
    sender: r.sender,
    sentAt: r.sent_at,
    source: r.source,
    tag: r.tag,
    groupId: r.group_id,
    state: r.state,
    followUpDone: r.follow_up_done_at != null,
    opensTracked: r.opens_tracked !== 0,
    status,
    confidence,
    summary: {
      humanOpens: humanOpens.length,
      uncertainOpens: uncertainOpens.length,
      automatedOpens: o.length - humanOpens.length - uncertainOpens.length,
      ignoredSenderOpens: r.ignored_opens,
      humanClicks: humanClicks.length,
      automatedClicks: c.length - humanClicks.length,
      firstHumanOpenAt: humanOpens[0]?.at ?? null,
      lastHumanOpenAt: humanOpens.at(-1)?.at ?? null,
      lastActivityAt: real.length ? Math.max(...real) : null,
    },
    opens: o.map(shapeEvent),
    clicks: c.map(shapeEvent),
  };
}

/**
 * Loads messages (aliased `m`) with their opens and clicks.
 * `where` uses numbered placeholders ?1.. matching `binds`.
 */
export async function loadMessages(
  env: Env,
  where: string,
  binds: unknown[],
  limit: number,
  offset = 0,
): Promise<ShapedMessage[]> {
  const msgs = await env.DB.prepare(
    `SELECT m.id, m.subject, m.recipients, m.sender, m.sent_at, m.source, m.ignored_opens, m.tag, m.group_id, m.state, m.follow_up_done_at, m.opens_tracked
     FROM messages m WHERE ${where} ORDER BY m.sent_at DESC LIMIT ?${binds.length + 1} OFFSET ?${binds.length + 2}`,
  )
    .bind(...binds, limit, offset)
    .all<MessageRow>();
  const rows = msgs.results ?? [];
  if (!rows.length) return [];

  const openMap = new Map<string, EventRow[]>();
  const clickMap = new Map<string, EventRow[]>();
  const push = (m: Map<string, EventRow[]>, e: EventRow) => (m.get(e.message_id) ?? m.set(e.message_id, []).get(e.message_id)!).push(e);
  // D1 allows 100 bound parameters per statement, so fetch events in chunks of ids.
  for (let i = 0; i < rows.length; i += 90) {
    const ids = rows.slice(i, i + 90).map((r) => r.id);
    const ph = ids.map((_, k) => `?${k + 1}`).join(",");
    const [opens, clicks] = await env.DB.batch<EventRow>([
      env.DB.prepare(
        `SELECT message_id, opened_at AS at, ip, user_agent, country, as_org, classification, confidence, reason
         FROM opens WHERE message_id IN (${ph}) ORDER BY opened_at LIMIT 20000`,
      ).bind(...ids),
      env.DB.prepare(
        `SELECT message_id, clicked_at AS at, ip, user_agent, country, as_org, classification, confidence, reason, url
         FROM clicks WHERE message_id IN (${ph}) ORDER BY clicked_at LIMIT 20000`,
      ).bind(...ids),
    ]);
    for (const e of opens.results ?? []) push(openMap, e);
    for (const e of clicks.results ?? []) push(clickMap, e);
  }
  return rows.map((r) => shape(r, openMap.get(r.id) ?? [], clickMap.get(r.id) ?? []));
}
