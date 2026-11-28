/* global Office */
/**
 * "Send individually": turns one draft with several recipients into one draft per
 * recipient, each with its own tracking pixel (and links), so opens and clicks are
 * known per person. One email can only carry one pixel, so separate copies are the
 * only way to tell recipients apart.
 *
 * Two steps, because of how Outlook works: the copies are PREPARED while composing (that is
 * where the text and the recipients are), but Outlook only lets an add-in OPEN a new pre-filled
 * message while the user is reading an email (`displayNewMessageForm*`: "Applicable Outlook
 * mode: Read"; in compose mode the functions do not exist). So prepared copies are kept in the
 * browser (pendingCopies.ts) and opened from the pane once any email is selected.
 */
import { registerBatch } from "./api";
import { ownOrigins, type TrackerSettings } from "./config";
import { composeItem, getAllRecipients, getBodyHtml, getBodyType, getFromAddress, getSession, getSubject, mark, senderEmail, SESSION_TAG } from "./mailbox";
import { savePending, type PendingBatch } from "./pendingCopies";
import { removeSignatureBlock } from "./signature";
import { shouldTrackLinks } from "./trackFlow";
import { appendPixel, extractLinks, rewriteLinks, stripTrackingPixels } from "./tracking";

export const MAX_INDIVIDUAL = 50;
/** Outlook rejects very large bodies when opening a pre-filled compose window. */
const MAX_BODY_CHARS = 30_000;

export interface IndividualDraft {
  recipient: string;
  subject: string;
  htmlBody: string;
}

type NewMessageMailbox = {
  displayNewMessageFormAsync?: (p: unknown, cb: (r: Office.AsyncResult<void>) => void) => void;
  displayNewMessageForm?: (p: unknown) => void;
};
const newMessageMailbox = () => Office.context.mailbox as unknown as NewMessageMailbox;

/** True where Outlook can open a new pre-filled message from the pane (while reading an email, not while composing). */
export function canOpenDrafts(): boolean {
  try {
    const mb = newMessageMailbox();
    return typeof mb.displayNewMessageFormAsync === "function" || typeof mb.displayNewMessageForm === "function";
  } catch {
    return false;
  }
}

/** Opens one pre-filled compose window. Call from a click so the browser doesn't block the window. */
export function openDraft(d: IndividualDraft): Promise<void> {
  return openCompose({ toRecipients: [d.recipient], subject: d.subject, htmlBody: d.htmlBody });
}

function openCompose(params: { toRecipients: string[]; subject: string; htmlBody: string }): Promise<void> {
  const mb = newMessageMailbox();
  mark(`openCompose: async=${typeof mb.displayNewMessageFormAsync} sync=${typeof mb.displayNewMessageForm}`);
  if (typeof mb.displayNewMessageFormAsync === "function") {
    return new Promise((resolve, reject) =>
      mb.displayNewMessageFormAsync!(params, (r) =>
        r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(r.error?.message ?? "Outlook couldn't open the draft")),
      ),
    );
  }
  if (typeof mb.displayNewMessageForm === "function") {
    mb.displayNewMessageForm(params);
    return Promise.resolve();
  }
  return Promise.reject(new Error("Outlook can only open a new draft while you're reading an email. Select any email, then open the copies from this pane."));
}

export async function previewIndividual(): Promise<{ recipients: string[]; subject: string }> {
  const item = composeItem();
  const [recipients, subject] = await Promise.all([getAllRecipients(item), getSubject(item)]);
  return { recipients, subject };
}

/**
 * Registers one tracked copy per recipient and keeps the prepared copies in this browser,
 * ready to be opened from the pane (see the note at the top of this file).
 * `dropSignature`: leave the signature block out of the copies (Outlook usually adds the
 * default signature to new drafts itself, which would otherwise duplicate it).
 */
export async function prepareIndividualCopies(s: TrackerSettings, dropSignature: boolean): Promise<PendingBatch> {
  const item = composeItem();
  if ((await getBodyType(item)) !== Office.CoercionType.Html) throw new Error("This is a plain-text email; tracking needs HTML format.");
  const [rawHtml, subject, recipients, from, tag, withLinks] = await Promise.all([
    getBodyHtml(item),
    getSubject(item),
    getAllRecipients(item),
    getFromAddress(item),
    getSession(item, SESSION_TAG),
    shouldTrackLinks(item, s),
  ]);
  if (recipients.length < 2) throw new Error("Add at least two recipients (To, Cc or Bcc) first.");
  if (recipients.length > MAX_INDIVIDUAL) throw new Error(`That's ${recipients.length} recipients; the limit is ${MAX_INDIVIDUAL} at a time.`);
  const origins = ownOrigins(s);
  let html = stripTrackingPixels(rawHtml, origins);
  if (dropSignature) html = removeSignatureBlock(html);
  if (html.length > MAX_BODY_CHARS) throw new Error("This email is too long to copy into individual drafts. Shorten it or remove pasted images.");
  const links = withLinks ? extractLinks(html, origins) : [];

  const batch = await registerBatch(s, { subject, recipients, sender: from, tag: tag || undefined, links });
  const pending: PendingBatch = {
    id: batch.groupId,
    mailbox: senderEmail() ?? "",
    subject,
    createdAt: Date.now(),
    skipped: batch.skipped,
    items: batch.items.map((it) => ({
      recipient: it.recipient,
      id: it.id,
      htmlBody: appendPixel(withLinks ? rewriteLinks(html, it.trackedLinks) : html, it.pixelUrl),
    })),
  };
  if (pending.items.length) savePending(pending);
  mark(`individual: ${pending.items.length} copies saved for later (${batch.skipped.length} skipped)`);
  return pending;
}
