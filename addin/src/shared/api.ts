import { apiOrigin, type TrackerSettings } from "./config";
import { mark } from "./mailbox";

export type Confidence = "high" | "medium" | "low" | "none";
export type Status = "clicked" | "opened" | "possibly_opened" | "automated_only" | "not_opened";
export type Tier = "hot" | "warm" | "cold" | "none";

export interface RegisterRequest {
  id: string;
  subject: string;
  recipients: string[];
  sender?: string;
  sentAt?: number;
  source: "onsend" | "manual" | "mobile-compose";
  links?: string[];
  tag?: string | null;
  /** Tracking ids already in the body (an individual copy keeps its pre-registered id). */
  candidateIds?: string[];
}

export interface RegisterResponse {
  /** false when a recipient is on the never-track list, or the email goes to colleagues only: no pixel must be inserted. */
  tracked?: boolean;
  reason?: string;
  matched?: string[];
  id: string;
  sentAt: number;
  pixelUrl: string;
  trackedLinks: Record<string, string>;
  /** Signature stored on the backend for the sender address, if any. */
  signature?: string | null;
  origins?: string[];
}

export interface BatchItem {
  recipient: string;
  id: string;
  pixelUrl: string;
  trackedLinks: Record<string, string>;
}
export interface BatchResponse {
  groupId: string;
  items: BatchItem[];
  skipped: string[];
  origins?: string[];
}

export interface TrackedEvent {
  at: number;
  ip: string | null;
  userAgent: string | null;
  country: string | null;
  network: string | null;
  classification: "human" | "uncertain" | "automated";
  confidence?: Confidence;
  reason: string | null;
  url?: string;
}

export interface TrackedMessage {
  id: string;
  subject: string;
  recipients: string[];
  sender: string | null;
  sentAt: number;
  source: string;
  tag?: string | null;
  groupId?: string | null;
  state?: string;
  /** Ticked off the follow-up suggestions by the sender. */
  followUpDone?: boolean;
  status: Status;
  confidence?: Confidence;
  summary: {
    humanOpens: number;
    uncertainOpens?: number;
    automatedOpens: number;
    ignoredSenderOpens: number;
    humanClicks: number;
    automatedClicks: number;
    firstHumanOpenAt: number | null;
    lastHumanOpenAt: number | null;
    lastActivityAt?: number | null;
  };
  opens: TrackedEvent[];
  clicks: TrackedEvent[];
}

export interface UserSettings {
  neverTrack: string[];
  /** Also track emails that go only to colleagues. Off by default. */
  trackInternal?: boolean;
  alertOnOpen: boolean;
  alertOnClick: boolean;
  webhookUrl: string;
  digestEnabled: boolean;
  digestHour: number;
  timezone: string;
}
export interface Account {
  id: string;
  name: string;
  email: string | null;
  role: "admin" | "member";
  settings: UserSettings;
}
export interface TeamUser {
  id: string;
  name: string;
  email: string | null;
  role: string;
  /** Microsoft sign-in names linked to this account. */
  microsoft?: string[];
  createdAt: number;
  lastSeen: number | null;
  messages: number;
}

export interface DealSummary {
  tag: string;
  messages: number;
  lastSentAt: number;
  opened: number;
  clicked: number;
}
export interface RecipientEngagement {
  email: string;
  sent: number;
  opened: number;
  possiblyOpened: number;
  clicked: number;
  lastActivityAt: number | null;
  score: number;
  tier: Tier;
  exact: boolean;
}
export interface DealDetail {
  tag: string;
  totals: { messages: number; opened: number; clicked: number };
  recipients: RecipientEngagement[];
  messages: TrackedMessage[];
}
export interface Digest {
  since: number;
  until: number;
  sent: number;
  /** Exact totals; the lists are capped. */
  counts?: { opened: number; clicked: number; needsFollowUp: number; quiet?: number };
  opened: TrackedMessage[];
  clicked: TrackedMessage[];
  needsFollowUp: TrackedMessage[];
  /** Opened twice or more, or clicked, then nothing for two days. Absent on an older tracker. */
  quiet?: TrackedMessage[];
}

export class ApiError extends Error {
  constructor(
    public status: number,
    public body: string,
  ) {
    super(`Tracker API ${status}: ${body}`);
  }
}

async function request<T>(s: TrackerSettings, path: string, init: RequestInit = {}, timeoutMs = 8000): Promise<T> {
  if (!s.apiKey) throw new Error("No API key configured. Open the Email Tracker pane > Settings.");
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  mark(`start fetch ${init.method ?? "GET"} ${path.split("?")[0]}`);
  try {
    const res = await fetch(apiOrigin(s) + path, {
      ...init,
      signal: ctrl.signal,
      headers: { Authorization: `Bearer ${s.apiKey}`, "Content-Type": "application/json", ...(init.headers ?? {}) },
    });
    mark(`fetch status ${res.status}`);
    if (!res.ok) throw new ApiError(res.status, await res.text());
    return (res.status === 204 ? undefined : await res.json()) as T;
  } finally {
    clearTimeout(timer);
  }
}

const send = (method: string, body?: unknown): RequestInit => ({ method, body: body === undefined ? undefined : JSON.stringify(body) });

// ---- messages
export const registerMessage = (s: TrackerSettings, body: RegisterRequest) =>
  request<RegisterResponse>(s, "/messages", send("POST", body));

export const registerBatch = (
  s: TrackerSettings,
  body: { subject: string; recipients: string[]; sender?: string; tag?: string | null; links?: string[] },
) => request<BatchResponse>(s, "/messages/batch", send("POST", body), 15000);

export const updateMessage = (s: TrackerSettings, id: string, body: Partial<RegisterRequest>) =>
  request<{ ok: true; tracked?: boolean; reason?: string }>(s, `/messages/${encodeURIComponent(id)}`, send("PATCH", body));

/** Tick an email off the follow-up suggestions (or put it back). */
export const setFollowUpDone = (s: TrackerSettings, id: string, done: boolean) =>
  request<{ ok: true }>(s, `/messages/${encodeURIComponent(id)}`, send("PATCH", { followUpDone: done }));
export const deleteMessage = (s: TrackerSettings, id: string) =>
  request<{ ok: true }>(s, `/messages/${encodeURIComponent(id)}`, send("DELETE"));

export const listMessages = (
  s: TrackerSettings,
  opts: { sender?: string; tag?: string; ids?: string[]; limit?: number } = {},
) => {
  const q = new URLSearchParams();
  if (opts.sender) q.set("sender", opts.sender);
  if (opts.tag) q.set("tag", opts.tag);
  if (opts.ids?.length) q.set("ids", opts.ids.join(","));
  q.set("limit", String(opts.limit ?? 50));
  return request<{ messages: TrackedMessage[] }>(s, `/messages?${q}`);
};

// ---- deals, digest
export const listDeals = (s: TrackerSettings) => request<{ deals: DealSummary[] }>(s, "/deals");
export const getDeal = (s: TrackerSettings, tag: string) => request<DealDetail>(s, `/deals/${encodeURIComponent(tag)}`);
export const getDigest = (s: TrackerSettings, hours = 24) => request<Digest>(s, `/digest?hours=${hours}`);

// ---- account, team
export const getMe = (s: TrackerSettings) => request<Account>(s, "/me");
export const patchMe = (s: TrackerSettings, body: { name?: string; email?: string | null; settings?: Partial<UserSettings> }) =>
  request<Account>(s, "/me", send("PATCH", body));
/** Admin: each person's totals for a period. Never subjects or recipients. */
export interface TeamActivity {
  days: number;
  since: number;
  totals: { people: number; active: number; sent: number; opened: number; clicked: number };
  people: { id: string; name: string; email: string | null; role: string; lastSeen: number | null; sent: number; opened: number; clicked: number; lastSentAt: number | null }[];
}
export const getTeamActivity = (s: TrackerSettings, days = 30) => request<TeamActivity>(s, `/team?days=${days}`);
export const listUsers = (s: TrackerSettings) => request<{ users: TeamUser[] }>(s, "/users");
export const createUser = (s: TrackerSettings, body: { name: string; email?: string }) =>
  request<{ user: TeamUser; apiKey: string }>(s, "/users", send("POST", body));
export const deleteUser = (s: TrackerSettings, id: string) => request<{ ok: true }>(s, `/users/${encodeURIComponent(id)}`, send("DELETE"));
export const setUserRole = (s: TrackerSettings, id: string, role: "admin" | "member") =>
  request<{ ok: true }>(s, `/users/${encodeURIComponent(id)}`, send("PATCH", { role }));
export const rotateUserKey = (s: TrackerSettings, id: string) =>
  request<{ apiKey: string }>(s, `/users/${encodeURIComponent(id)}/rotate-key`, send("POST"));

// ---- push notifications
export const getPushKey = (s: TrackerSettings) => request<{ publicKey: string }>(s, "/push/key");
export const pushSubscribe = (s: TrackerSettings, body: unknown) => request<{ ok: true }>(s, "/push/subscribe", send("POST", body));
export const pushUnsubscribe = (s: TrackerSettings, endpoint: string) =>
  request<{ ok: true }>(s, "/push/subscribe", send("DELETE", { endpoint }));
export const pushTest = (s: TrackerSettings) =>
  request<{ push: { endpointHost: string; status: number | string }[]; webhook: number | string | null }>(s, "/push/test", send("POST"), 15000);
export const listPushSubscriptions = (s: TrackerSettings) =>
  request<{ subscriptions: { endpoint: string; label: string | null; createdAt: number; lastOk: number | null }[] }>(s, "/push/subscriptions");

// ---- signatures
/** Signature saved for a sending address (null if none saved). */
export async function getSignature(s: TrackerSettings, email: string): Promise<string | null> {
  try {
    const r = await request<{ html: string }>(s, `/signatures/${encodeURIComponent(email.toLowerCase())}`, {}, 5000);
    return r.html;
  } catch (e) {
    if (e instanceof ApiError && e.status === 404) return null;
    throw e;
  }
}

export const putSignature = (s: TrackerSettings, email: string, html: string) =>
  request<{ ok: true }>(s, `/signatures/${encodeURIComponent(email.toLowerCase())}`, html ? send("PUT", { html }) : send("DELETE"));

/**
 * Fire-and-forget diagnostic report (steps reached, timings, Outlook client info).
 * Uses keepalive so it can finish after the handler signals completion. Never throws.
 */
/**
 * Diagnostics must never carry who an email is to or what it is about. Call sites log counts only;
 * this is the backstop: every email address in any string is replaced, as are deal names and
 * addresses inside request paths. The mailbox the add-in runs in (`client.mailbox`) is kept.
 */
export function scrubDiagnostics(v: unknown, key = ""): unknown {
  if (typeof v === "string") {
    if (key === "mailbox") return v;
    return v
      .replace(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, "[address]")
      .replace(/\/(deals|signatures)\/[^\s?"']+/g, "/$1/[redacted]");
  }
  if (Array.isArray(v)) return v.map((x) => scrubDiagnostics(x));
  if (v && typeof v === "object") {
    const out: Record<string, unknown> = {};
    for (const [k, x] of Object.entries(v)) out[k] = scrubDiagnostics(x, k);
    return out;
  }
  return v;
}

export function sendDiagnostics(s: TrackerSettings, data: Record<string, unknown>): void {
  try {
    if (!s.apiKey || s.diagnostics === false) return;
    fetch(apiOrigin(s) + "/diag", {
      method: "POST",
      keepalive: true,
      headers: { Authorization: `Bearer ${s.apiKey}`, "Content-Type": "application/json" },
      body: JSON.stringify(scrubDiagnostics(data)).slice(0, 8000),
    }).catch(() => undefined);
  } catch {
    /* diagnostics are best-effort */
  }
}

// ---- sign in with Microsoft (these work without a saved key)
export interface MicrosoftSignInResult {
  token: string;
  created: boolean;
  user: Account;
  signedInAs: string;
}

async function open<T>(s: TrackerSettings, path: string, init: RequestInit = {}, timeoutMs = 10000): Promise<T> {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  try {
    const res = await fetch(apiOrigin(s) + path, {
      ...init,
      signal: ctrl.signal,
      headers: { "Content-Type": "application/json", ...(s.apiKey ? { Authorization: `Bearer ${s.apiKey}` } : {}), ...(init.headers ?? {}) },
    });
    if (!res.ok) throw new ApiError(res.status, await res.text());
    return (await res.json()) as T;
  } finally {
    clearTimeout(timer);
  }
}

export const authConfig = (s: TrackerSettings) => open<{ microsoft: { clientId: string } | null }>({ ...s, apiKey: "" }, "/auth/config");
/** With a key or session saved, this links the Microsoft account to that tracker account. */
export const microsoftSignIn = (s: TrackerSettings, idToken: string, label: string) =>
  open<MicrosoftSignInResult>(s, "/auth/microsoft", send("POST", { idToken, label }));
export const signOutSession = (s: TrackerSettings) => open<{ ok: true }>(s, "/auth/signout", send("POST"));

// ---- Claude connector approval (connect.html)
export interface PendingConnection {
  clientName: string;
  /** Host the person is sent back to after choosing (Claude's). */
  redirectHost: string;
}
export const connectorPending = (s: TrackerSettings, req: string) =>
  open<PendingConnection>({ ...s, apiKey: "" }, `/auth/connector?req=${encodeURIComponent(req)}`);
export const connectorApprove = (s: TrackerSettings, req: string, approve: boolean) =>
  open<{ redirectTo: string }>(s, "/auth/connector", send("POST", { req, approve }));

// ---- apps (Claude) this person has connected
export interface ConnectedApp {
  id: string;
  client: string;
  createdAt: number;
  expiresAt: number | null;
}
export const listConnectors = (s: TrackerSettings) => request<{ connectors: ConnectedApp[] }>(s, "/me/connectors");
export const disconnectConnector = (s: TrackerSettings, id: string) =>
  request<{ ok: true }>(s, `/me/connectors/${encodeURIComponent(id)}`, send("DELETE"));
