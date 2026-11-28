/* global Office, window, navigator, Notification */
/**
 * Error reports from the task pane and the dashboard (roadmap B1).
 *
 * The event handlers already report their steps to the backend (`POST /diag`); this does the
 * same for errors the user sees in the pane, so a failure can be read from the tracker instead
 * of from a screenshot. Reports never contain subjects, recipients or message bodies: only
 * where it failed, the error text, the steps reached and which Outlook or browser it was.
 * `sendDiagnostics` honours the "Send diagnostic reports" switch and never throws.
 */
import { sendDiagnostics } from "./api";
import { inOutlook, loadSettings, type TrackerSettings } from "./config";
import { isComposeMode, trace } from "./mailbox";

const MAX_REPORTS_PER_PAGE = 25;
const REPEAT_WINDOW_MS = 60_000;
const recent = new Map<string, number>();
let sent = 0;

const kind = (v: unknown): string => (v === null ? "null" : typeof v);

/** What this page is running in. Safe to call anywhere; never throws. */
export function paneInfo(): Record<string, unknown> {
  const info: Record<string, unknown> = {};
  try {
    info.surface = inOutlook() ? (isComposeMode() ? "pane-compose" : "pane-read") : "dashboard";
  } catch {
    info.surface = "unknown";
  }
  try {
    if (inOutlook()) {
      const d = Office.context.diagnostics;
      const mb = Office.context.mailbox as unknown as Record<string, unknown>;
      const supports = (v: string) => Office.context.requirements.isSetSupported("Mailbox", v);
      info.mailbox = Office.context.mailbox?.userProfile?.emailAddress;
      info.host = d?.host;
      info.platform = d?.platform;
      info.version = d?.version;
      info.sets = ["1.6", "1.9", "1.10", "1.11", "1.12", "1.13"].filter(supports).join(",");
      // Which "open another window" functions this Outlook offers in the current mode.
      info.api = {
        displayNewMessageForm: kind(mb.displayNewMessageForm),
        displayNewMessageFormAsync: kind(mb.displayNewMessageFormAsync),
        displayReplyForm: kind((mb.item as Record<string, unknown> | null)?.displayReplyForm),
      };
    }
  } catch {
    /* best effort */
  }
  try {
    info.framed = window.self !== window.top;
  } catch {
    info.framed = true; // a cross-origin parent throws: we are in a frame
  }
  try {
    info.notifications = typeof Notification === "undefined" ? "unsupported" : Notification.permission;
    info.serviceWorker = "serviceWorker" in navigator;
    info.push = "PushManager" in window;
    info.standalone =
      (navigator as unknown as { standalone?: boolean }).standalone === true ||
      (typeof window.matchMedia === "function" && window.matchMedia("(display-mode: standalone)").matches);
  } catch {
    /* best effort */
  }
  return info;
}

export function describeError(e: unknown): { message: string; name?: string; stack?: string } {
  if (e instanceof Error) return { message: e.message, name: e.name, stack: (e.stack ?? "").split("\n").slice(0, 6).join("\n").slice(0, 900) };
  if (e && typeof e === "object") {
    const o = e as { message?: unknown; name?: unknown; code?: unknown };
    // Office.js errors are plain objects: { name, message, code }.
    if (typeof o.message === "string") return { message: o.message, name: [o.name, o.code].filter((x) => x !== undefined).join(" ") || undefined };
    try {
      return { message: JSON.stringify(e).slice(0, 500) };
    } catch {
      return { message: String(e) };
    }
  }
  return { message: String(e) };
}

/**
 * Reports an error shown to the user. `where` names the action ("individual.openDraft",
 * "push.enable"); `extra` must not contain message content or addresses.
 */
export function reportPaneError(where: string, error: unknown, extra: Record<string, unknown> = {}, s: TrackerSettings = loadSettings()): void {
  try {
    const err = describeError(error);
    const key = `${where}|${err.message}`;
    const now = Date.now();
    const last = recent.get(key);
    if (last !== undefined && now - last < REPEAT_WINDOW_MS) return;
    if (sent >= MAX_REPORTS_PER_PAGE) return;
    recent.set(key, now);
    sent++;
    sendDiagnostics(s, { handler: "pane-error", where, error: err, ...extra, trace: trace.slice(-25), client: paneInfo() });
  } catch {
    /* reporting must never break the pane */
  }
}

/** Reports errors nothing else caught (a crash while drawing the pane, a rejected promise). */
export function installGlobalErrorReporting(): void {
  try {
    window.addEventListener("error", (ev) => reportPaneError("window.error", ev.error ?? ev.message, { at: `${ev.filename ?? ""}:${ev.lineno ?? ""}` }));
    window.addEventListener("unhandledrejection", (ev) => reportPaneError("unhandledrejection", ev.reason));
  } catch {
    /* best effort */
  }
}

/** For tests. */
export function resetReportLimits(): void {
  recent.clear();
  sent = 0;
}
