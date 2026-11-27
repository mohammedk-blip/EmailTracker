/* global Office */
/**
 * Promise wrappers around the callback-style Office.js compose APIs.
 */

type Compose = Office.MessageCompose;

function wrap<T>(fn: (cb: (r: Office.AsyncResult<T>) => void) => void): Promise<T> {
  return new Promise((resolve, reject) =>
    fn((r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve(r.value) : reject(r.error))),
  );
}

export const composeItem = () => Office.context.mailbox.item as unknown as Compose;

export const getBodyHtml = (item: Compose) =>
  wrap<string>((cb) => item.body.getAsync(Office.CoercionType.Html, cb));

export const setBodyHtml = (item: Compose, html: string) =>
  wrap<void>((cb) => item.body.setAsync(html, { coercionType: Office.CoercionType.Html }, cb));

export const getBodyType = (item: Compose) => wrap<Office.CoercionType>((cb) => item.body.getTypeAsync(cb));

export const getSubject = (item: Compose) => wrap<string>((cb) => item.subject.getAsync(cb));

export async function getAllRecipients(item: Compose): Promise<string[]> {
  const fields = [item.to, item.cc, item.bcc].filter(Boolean) as Office.Recipients[];
  const lists = await Promise.all(
    fields.map((f) => wrap<Office.EmailAddressDetails[]>((cb) => f.getAsync(cb)).catch(() => [])),
  );
  return [...new Set(lists.flat().map((r) => r.emailAddress).filter(Boolean))];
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

export async function getSession(item: Compose, key: string): Promise<string | undefined> {
  if (!item.sessionData) return undefined;
  try {
    return await wrap<string>((cb) => item.sessionData.getAsync(key, cb));
  } catch {
    return undefined; // key not set yet
  }
}

export async function setSession(item: Compose, key: string, value: string): Promise<void> {
  if (!item.sessionData) throw new Error("This Outlook version doesn't support per-email settings (Mailbox 1.11).");
  await wrap<void>((cb) => item.sessionData.setAsync(key, value, cb));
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
