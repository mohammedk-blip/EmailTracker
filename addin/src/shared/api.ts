import { apiOrigin, type TrackerSettings } from "./config";
import { mark } from "./mailbox";

export interface RegisterRequest {
  id: string;
  subject: string;
  recipients: string[];
  sender?: string;
  sentAt?: number;
  source: "onsend" | "manual" | "mobile-compose";
  links?: string[];
}

export interface RegisterResponse {
  id: string;
  sentAt: number;
  pixelUrl: string;
  trackedLinks: Record<string, string>;
  /** Signature stored on the backend for the sender address, if any. */
  signature?: string | null;
}

export interface TrackedEvent {
  at: number;
  ip: string | null;
  userAgent: string | null;
  country: string | null;
  network: string | null;
  classification: "human" | "automated";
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
  status: "not_opened" | "automated_only" | "opened" | "clicked";
  summary: {
    humanOpens: number;
    automatedOpens: number;
    ignoredSenderOpens: number;
    humanClicks: number;
    automatedClicks: number;
    firstHumanOpenAt: number | null;
    lastHumanOpenAt: number | null;
  };
  opens: TrackedEvent[];
  clicks: TrackedEvent[];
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
    if (!res.ok) throw new Error(`Tracker API ${res.status}: ${await res.text()}`);
    return (await res.json()) as T;
  } finally {
    clearTimeout(timer);
  }
}

export const registerMessage = (s: TrackerSettings, body: RegisterRequest) =>
  request<RegisterResponse>(s, "/messages", { method: "POST", body: JSON.stringify(body) });

export const updateMessage = (s: TrackerSettings, id: string, body: Partial<RegisterRequest>) =>
  request<{ ok: true }>(s, `/messages/${encodeURIComponent(id)}`, { method: "PATCH", body: JSON.stringify(body) });

/** Signature saved for a sending address (null if none saved). */
export async function getSignature(s: TrackerSettings, email: string): Promise<string | null> {
  try {
    const r = await request<{ html: string }>(s, `/signatures/${encodeURIComponent(email.toLowerCase())}`, {}, 5000);
    return r.html;
  } catch (e) {
    if (e instanceof Error && /Tracker API 404/.test(e.message)) return null;
    throw e;
  }
}

export const putSignature = (s: TrackerSettings, email: string, html: string) =>
  request<{ ok: true }>(s, `/signatures/${encodeURIComponent(email.toLowerCase())}`, {
    method: html ? "PUT" : "DELETE",
    body: html ? JSON.stringify({ html }) : undefined,
  });

export const listMessages = (s: TrackerSettings, opts: { sender?: string; limit?: number } = {}) => {
  const q = new URLSearchParams();
  if (opts.sender) q.set("sender", opts.sender);
  q.set("limit", String(opts.limit ?? 50));
  return request<{ messages: TrackedMessage[] }>(s, `/messages?${q}`);
};

/**
 * Fire-and-forget diagnostic report (steps reached, timings, Outlook client info).
 * Uses keepalive so it can finish after the handler signals completion. Never throws.
 */
export function sendDiagnostics(s: TrackerSettings, data: Record<string, unknown>): void {
  try {
    if (!s.apiKey) return;
    fetch(apiOrigin(s) + "/diag", {
      method: "POST",
      keepalive: true,
      headers: { Authorization: `Bearer ${s.apiKey}`, "Content-Type": "application/json" },
      body: JSON.stringify(data).slice(0, 8000),
    }).catch(() => undefined);
  } catch {
    /* diagnostics are best-effort */
  }
}
