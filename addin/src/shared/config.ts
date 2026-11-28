/* global Office */

/** Injected at build time by webpack (TRACKER_API_URL). Can be overridden in Settings. */
declare const __TRACKER_API_URL__: string;
export const DEFAULT_API_URL: string =
  typeof __TRACKER_API_URL__ === "string" && __TRACKER_API_URL__ ? __TRACKER_API_URL__ : "http://localhost:8787";

export interface TrackerSettings {
  apiUrl: string;
  apiKey: string;
  /** Default for new emails; the compose toggle can override per email. */
  trackByDefault: boolean;
  /** Rewrite links into tracked redirect links. */
  trackLinks: boolean;
  /** Outlook mobile: add the pixel via the signature on every new message. */
  trackOnMobile: boolean;
  /** Outlook mobile replaces the signature, so the user's own signature (HTML) goes here. */
  mobileSignatureHtml: string;
}

export const DEFAULT_SETTINGS: TrackerSettings = {
  apiUrl: DEFAULT_API_URL,
  apiKey: "",
  trackByDefault: true,
  trackLinks: false,
  trackOnMobile: false,
  mobileSignatureHtml: "",
};

const KEY = "trackerSettings";

/** True when running inside Outlook (task pane / event runtime), false on the standalone dashboard page. */
export function inOutlook(): boolean {
  try {
    return !!Office.context?.mailbox;
  } catch {
    return false;
  }
}

/**
 * Inside Outlook, settings live in roaming settings and follow the mailbox to every
 * Outlook client. On the standalone dashboard (a plain browser tab) they are kept in
 * this browser's localStorage instead.
 */
export function loadSettings(): TrackerSettings {
  try {
    if (inOutlook()) {
      const raw = Office.context.roamingSettings.get(KEY) as Partial<TrackerSettings> | undefined;
      return { ...DEFAULT_SETTINGS, ...(raw ?? {}) };
    }
    const raw = JSON.parse(window.localStorage.getItem(KEY) || "{}") as Partial<TrackerSettings>;
    return { ...DEFAULT_SETTINGS, ...raw };
  } catch {
    return { ...DEFAULT_SETTINGS };
  }
}

export function saveSettings(s: TrackerSettings): Promise<void> {
  if (!inOutlook()) {
    try {
      window.localStorage.setItem(KEY, JSON.stringify(s));
      return Promise.resolve();
    } catch (e) {
      return Promise.reject(new Error("This browser blocked saving settings (private mode?)."));
    }
  }
  return new Promise((resolve, reject) => {
    Office.context.roamingSettings.set(KEY, s);
    Office.context.roamingSettings.saveAsync((r) =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error),
    );
  });
}

export function apiOrigin(s: TrackerSettings): string {
  return s.apiUrl.replace(/\/+$/, "");
}
