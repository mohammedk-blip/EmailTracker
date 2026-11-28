/* global Office */
/**
 * Promise wrappers around the callback-style Office.js compose APIs.
 */

type Compose = Office.MessageCompose;

/** Steps reached by the current handler, reported to the backend for diagnosis. */
export const trace: string[] = [];
let T0 = Date.now();
export const mark = (step: string) => trace.push(`${Date.now() - T0}ms ${step}`);
/** Starts a fresh trace, so one email's steps never ride along with the next report. */
export function resetTrace(): void {
  trace.length = 0;
  T0 = Date.now();
}

/**
 * Wraps a callback-style Office.js call. Some Outlook clients occasionally never
 * invoke the callback; without a limit the on-send handler would wait forever and
 * Outlook would show "taking longer than expected". So every call gets a timeout.
 */
function wrap<T>(label: string, fn: (cb: (r: Office.AsyncResult<T>) => void) => void, timeoutMs = 5000): Promise<T> {
  mark(`start ${label}`);
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      mark(`TIMEOUT ${label}`);
      reject(new Error(`Outlook didn't answer ${label} within ${timeoutMs / 1000}s`));
    }, timeoutMs);
    try {
      fn((r) => {
        clearTimeout(timer);
        mark(`${r.status === Office.AsyncResultStatus.Succeeded ? "ok" : "fail"} ${label}`);
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
        else reject(r.error);
      });
    } catch (e) {
      clearTimeout(timer);
      mark(`threw ${label}`);
      reject(e);
    }
  });
}

export const composeItem = () => Office.context.mailbox.item as unknown as Compose;

export const getBodyHtml = (item: Compose) =>
  wrap<string>("body.getAsync", (cb) => item.body.getAsync(Office.CoercionType.Html, cb));

export const setBodyHtml = (item: Compose, html: string) =>
  wrap<void>("body.setAsync", (cb) => item.body.setAsync(html, { coercionType: Office.CoercionType.Html }, cb));

export const getBodyType = (item: Compose) => wrap<Office.CoercionType>("body.getTypeAsync", (cb) => item.body.getTypeAsync(cb));

export const getSubject = (item: Compose) => wrap<string>("subject.getAsync", (cb) => item.subject.getAsync(cb));

export async function getAllRecipients(item: Compose): Promise<string[]> {
  const fields = [item.to, item.cc, item.bcc].filter(Boolean) as Office.Recipients[];
  const lists = await Promise.all(
    fields.map((f) => wrap<Office.EmailAddressDetails[]>("recipients.getAsync", (cb) => f.getAsync(cb)).catch(() => [])),
  );
  return [...new Set(lists.flat().map((r) => r.emailAddress).filter(Boolean))];
}

/**
 * The account in the From field (differs from the mailbox owner when sending from
 * another account or a unified inbox). Falls back to the mailbox owner.
 */
export async function getFromAddress(item: Compose): Promise<string | undefined> {
  try {
    if (item.from && typeof item.from.getAsync === "function") {
      const f = await wrap<Office.EmailAddressDetails>("from.getAsync", (cb) => item.from.getAsync(cb), 3000);
      if (f?.emailAddress) return f.emailAddress;
    }
  } catch {
    /* fall back below */
  }
  return senderEmail();
}

export function senderEmail(): string | undefined {
  try {
    return Office.context.mailbox.userProfile.emailAddress || undefined;
  } catch {
    return undefined;
  }
}

// --- per-item state shared between the task pane, the button and the on-send handler.
// sessionData is Mailbox 1.11 (on mobile: Android/iOS 4.2425+).

export const SESSION_TRACK = "tracker.track"; // "1" | "0"
export const SESSION_ID = "tracker.id";
export const SESSION_LINKS = "tracker.links"; // "1" | "0": per-email "track links" override
export const SESSION_TAG = "tracker.tag"; // deal / campaign label for this email

export async function getSession(item: Compose, key: string): Promise<string | undefined> {
  if (!item.sessionData) return undefined;
  try {
    return await wrap<string>(`sessionData.getAsync ${key}`, (cb) => item.sessionData.getAsync(key, cb));
  } catch {
    return undefined; // key not set yet
  }
}

export async function setSession(item: Compose, key: string, value: string): Promise<void> {
  if (!item.sessionData) throw new Error("This Outlook version doesn't support per-email settings (Mailbox 1.11).");
  await wrap<void>(`sessionData.setAsync ${key}`, (cb) => item.sessionData.setAsync(key, value, cb));
}

export function notify(item: Compose, key: string, message: string, error = false): void {
  try {
    const details: Office.NotificationMessageDetails = error
      ? { type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage, message: message.slice(0, 150) }
      : {
          type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
          message: message.slice(0, 150),
          icon: "Icon.16x16",
          persistent: false,
        };
    item.notificationMessages.replaceAsync(key, details);
  } catch {
    /* notifications are best-effort */
  }
}

/** Body of the email being read (read mode), as HTML. */
export function getReadBodyHtml(): Promise<string> {
  const item = Office.context.mailbox.item as unknown as Office.MessageRead;
  return wrap<string>("read body.getAsync", (cb) => item.body.getAsync(Office.CoercionType.Html, cb), 8000);
}

/** True when the open item is being composed (recipient fields are objects with getAsync). */
export function isComposeMode(): boolean {
  try {
    const item = Office.context.mailbox?.item as unknown as { to?: unknown } | null | undefined;
    return !!item && !!item.to && !Array.isArray(item.to);
  } catch {
    return false;
  }
}

export function hasItem(): boolean {
  try {
    return !!Office.context.mailbox?.item;
  } catch {
    return false;
  }
}
