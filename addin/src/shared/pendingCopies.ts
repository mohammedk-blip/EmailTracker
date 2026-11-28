/* global window */
/**
 * Prepared "Send individually" copies that are waiting to be opened.
 *
 * Outlook only lets an add-in open a new pre-filled message while the user is READING an
 * email (`displayNewMessageForm*` are read-mode functions). The copies are prepared in the
 * compose pane, so they are kept here, in this browser's storage for the add-in, until the
 * user selects any email and opens them from the pane. Nothing extra is sent to the tracker:
 * the email text stays on this device and is removed when the copies are finished or after
 * a week (the tracker forgets unsent copies after a week too).
 */

export interface PendingItem {
  recipient: string;
  /** Tracking id of this copy (its pixel is already in `htmlBody`). */
  id: string;
  htmlBody: string;
  opened?: boolean;
}

export interface PendingBatch {
  /** Group id given by the tracker for this set of copies. */
  id: string;
  /** Mailbox the copies were prepared in; they are only offered in that mailbox. */
  mailbox: string;
  subject: string;
  createdAt: number;
  items: PendingItem[];
  /** Recipients left out because they are on the never-track list. */
  skipped: string[];
}

const KEY = "trackerPendingCopies";
export const PENDING_MAX_AGE_MS = 7 * 24 * 3600 * 1000;

const sameMailbox = (a: string, b: string) => a.trim().toLowerCase() === b.trim().toLowerCase();

function readAll(now: number): PendingBatch[] {
  try {
    const raw = JSON.parse(window.localStorage.getItem(KEY) || "[]") as unknown;
    if (!Array.isArray(raw)) return [];
    return (raw as PendingBatch[]).filter(
      (b) => b && typeof b.id === "string" && Array.isArray(b.items) && b.items.length > 0 && now - (b.createdAt || 0) < PENDING_MAX_AGE_MS,
    );
  } catch {
    return [];
  }
}

function writeAll(list: PendingBatch[]): void {
  try {
    if (list.length) window.localStorage.setItem(KEY, JSON.stringify(list));
    else window.localStorage.removeItem(KEY);
  } catch {
    throw new Error(
      "This browser wouldn't save the prepared copies (storage is blocked or full). Shorten the email or allow site data for the add-in, then try again.",
    );
  }
}

/** Copies waiting in this mailbox, oldest first. Old ones are dropped. */
export function listPending(mailbox: string, now = Date.now()): PendingBatch[] {
  return readAll(now)
    .filter((b) => sameMailbox(b.mailbox, mailbox))
    .sort((a, b) => a.createdAt - b.createdAt);
}

/** Saves a prepared set (replacing one with the same id). Throws if the browser refuses. */
export function savePending(batch: PendingBatch, now = Date.now()): void {
  writeAll([...readAll(now).filter((b) => b.id !== batch.id), batch]);
  // Read it back: some embedded browsers accept the write and then drop it.
  if (!readAll(now).some((b) => b.id === batch.id)) {
    throw new Error("This Outlook didn't keep the prepared copies, so they can't be opened later. Please tell the person who set up Email Tracker.");
  }
}

export function markPendingOpened(batchId: string, recipient: string, now = Date.now()): void {
  const all = readAll(now);
  const b = all.find((x) => x.id === batchId);
  const it = b?.items.find((x) => x.recipient === recipient);
  if (!it) return;
  it.opened = true;
  writeAll(all);
}

export function removePending(batchId: string, now = Date.now()): void {
  writeAll(readAll(now).filter((b) => b.id !== batchId));
}
