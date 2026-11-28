/**
 * Engagement scoring: turns opens and clicks into a per-recipient hot / warm / cold ranking.
 * It is a heuristic for prioritising follow-ups, not a measurement.
 */
import { DAY_MS } from "./util";

export interface MessageSummary {
  humanOpens: number;
  uncertainOpens: number;
  automatedOpens: number;
  ignoredSenderOpens: number;
  humanClicks: number;
  automatedClicks: number;
  firstHumanOpenAt: number | null;
  lastHumanOpenAt: number | null;
  lastActivityAt: number | null;
}

export interface ScoredMessage {
  recipients: string[];
  sentAt: number;
  summary: MessageSummary;
}

export type Tier = "hot" | "warm" | "cold" | "none";

export interface RecipientEngagement {
  email: string;
  sent: number;
  opened: number;
  possiblyOpened: number;
  clicked: number;
  lastActivityAt: number | null;
  score: number;
  tier: Tier;
  /**
   * true when every email counted was sent to this recipient alone, so the activity is
   * certainly theirs. false when some emails had several recipients (one pixel is shared).
   */
  exact: boolean;
}

/** Points for one email, before recency and sharing are applied. */
export function messagePoints(s: MessageSummary): number {
  let p = 0;
  if (s.humanOpens > 0) p += 10 + 3 * Math.min(s.humanOpens - 1, 3);
  else if (s.uncertainOpens > 0) p += 3;
  if (s.humanClicks > 0) p += 25 + 5 * Math.min(s.humanClicks - 1, 2);
  return p;
}

export function recencyFactor(lastActivityAt: number | null, now: number): number {
  if (!lastActivityAt) return 0;
  const age = now - lastActivityAt;
  if (age <= 2 * DAY_MS) return 1;
  if (age <= 7 * DAY_MS) return 0.7;
  if (age <= 30 * DAY_MS) return 0.4;
  return 0.2;
}

export function tierFor(score: number): Tier {
  return score >= 30 ? "hot" : score >= 10 ? "warm" : score > 0 ? "cold" : "none";
}

export function scoreRecipients(messages: ScoredMessage[], now: number): RecipientEngagement[] {
  const by = new Map<string, RecipientEngagement & { raw: number }>();
  for (const m of messages) {
    const rcpts = [...new Set(m.recipients.map((r) => r.trim().toLowerCase()).filter(Boolean))];
    if (!rcpts.length) continue;
    const shared = rcpts.length > 1;
    const pts = (messagePoints(m.summary) * recencyFactor(m.summary.lastActivityAt, now)) / rcpts.length;
    for (const email of rcpts) {
      const e =
        by.get(email) ??
        ({ email, sent: 0, opened: 0, possiblyOpened: 0, clicked: 0, lastActivityAt: null, score: 0, tier: "none", exact: true, raw: 0 } as RecipientEngagement & { raw: number });
      e.sent++;
      if (m.summary.humanOpens > 0) e.opened++;
      else if (m.summary.uncertainOpens > 0) e.possiblyOpened++;
      if (m.summary.humanClicks > 0) e.clicked++;
      if (m.summary.lastActivityAt && (!e.lastActivityAt || m.summary.lastActivityAt > e.lastActivityAt)) e.lastActivityAt = m.summary.lastActivityAt;
      if (shared) e.exact = false;
      e.raw += pts;
      by.set(email, e);
    }
  }
  return [...by.values()]
    .map(({ raw, ...e }) => ({ ...e, score: Math.round(raw), tier: tierFor(Math.round(raw)) }))
    .sort((a, b) => b.score - a.score || (b.lastActivityAt ?? 0) - (a.lastActivityAt ?? 0) || a.email.localeCompare(b.email));
}
