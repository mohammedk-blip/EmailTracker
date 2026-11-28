/* global Office */
/**
 * "Send individually": turns one draft with several recipients into one draft per
 * recipient, each with its own tracking pixel (and links), so opens and clicks are
 * known per person. One email can only carry one pixel, so separate copies are the
 * only way to tell recipients apart.
 */
import { registerBatch } from "./api";
import { ownOrigins, type TrackerSettings } from "./config";
import { composeItem, getAllRecipients, getBodyHtml, getBodyType, getFromAddress, getSession, getSubject, mark, SESSION_TAG } from "./mailbox";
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

export interface PreparedCopies {
  drafts: IndividualDraft[];
  /** Recipients left out because they are on the never-track list. */
  skipped: string[];
}

/** Opens one pre-filled compose window. Call from a click so the browser doesn't block the window. */
export function openDraft(d: IndividualDraft): Promise<void> {
  return openCompose({ toRecipients: [d.recipient], subject: d.subject, htmlBody: d.htmlBody });
}

function openCompose(params: { toRecipients: string[]; subject: string; htmlBody: string }): Promise<void> {
  const mb = Office.context.mailbox as unknown as {
    displayNewMessageFormAsync?: (p: unknown, cb: (r: Office.AsyncResult<void>) => void) => void;
    displayNewMessageForm: (p: unknown) => void;
  };
  mark(`openCompose: async=${typeof mb.displayNewMessageFormAsync} sync=${typeof mb.displayNewMessageForm}`);
  if (typeof mb.displayNewMessageFormAsync === "function") {
    return new Promise((resolve, reject) =>
      mb.displayNewMessageFormAsync!(params, (r) =>
        r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(r.error?.message ?? "Outlook couldn't open the draft")),
      ),
    );
  }
  mb.displayNewMessageForm(params);
  return Promise.resolve();
}

export async function previewIndividual(): Promise<{ recipients: string[]; subject: string }> {
  const item = composeItem();
  const [recipients, subject] = await Promise.all([getAllRecipients(item), getSubject(item)]);
  return { recipients, subject };
}

/**
 * Registers one tracked copy per recipient and returns the drafts to open.
 * `dropSignature`: leave the signature block out of the copies (Outlook usually adds the
 * default signature to new drafts itself, which would otherwise duplicate it).
 */
export async function prepareIndividualCopies(s: TrackerSettings, dropSignature: boolean): Promise<PreparedCopies> {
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
  return {
    skipped: batch.skipped,
    drafts: batch.items.map((it) => ({
      recipient: it.recipient,
      subject,
      htmlBody: appendPixel(withLinks ? rewriteLinks(html, it.trackedLinks) : html, it.pixelUrl),
    })),
  };
}
