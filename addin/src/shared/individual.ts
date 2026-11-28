/* global Office */
/**
 * "Send individually": turns one draft with several recipients into one draft per
 * recipient, each with its own tracking pixel (and links), so opens and clicks are
 * known per person. One email can only carry one pixel, so separate copies are the
 * only way to tell recipients apart.
 */
import { registerBatch } from "./api";
import { ownOrigins, type TrackerSettings } from "./config";
import { composeItem, getAllRecipients, getBodyHtml, getBodyType, getFromAddress, getSession, getSubject, SESSION_TAG } from "./mailbox";
import { shouldTrackLinks } from "./trackFlow";
import { appendPixel, extractLinks, rewriteLinks, stripTrackingPixels } from "./tracking";

export const MAX_INDIVIDUAL = 50;
/** Outlook rejects very large bodies when opening a pre-filled compose window. */
const MAX_BODY_CHARS = 30_000;

export interface IndividualResult {
  opened: number;
  failed: { recipient: string; error: string }[];
  skipped: string[];
}

function openCompose(params: { toRecipients: string[]; subject: string; htmlBody: string }): Promise<void> {
  const mb = Office.context.mailbox as unknown as {
    displayNewMessageFormAsync?: (p: unknown, cb: (r: Office.AsyncResult<void>) => void) => void;
    displayNewMessageForm: (p: unknown) => void;
  };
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

const pause = (ms: number) => new Promise((r) => setTimeout(r, ms));

export async function previewIndividual(): Promise<{ recipients: string[]; subject: string }> {
  const item = composeItem();
  const [recipients, subject] = await Promise.all([getAllRecipients(item), getSubject(item)]);
  return { recipients, subject };
}

export async function createIndividualCopies(
  s: TrackerSettings,
  onProgress?: (done: number, total: number) => void,
): Promise<IndividualResult> {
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
  const html = stripTrackingPixels(rawHtml, origins);
  if (html.length > MAX_BODY_CHARS) throw new Error("This email is too long to copy into individual drafts. Shorten it or remove pasted images.");
  const links = withLinks ? extractLinks(html, origins) : [];

  const batch = await registerBatch(s, { subject, recipients, sender: from, tag: tag || undefined, links });
  const result: IndividualResult = { opened: 0, failed: [], skipped: batch.skipped };
  for (const it of batch.items) {
    const body = appendPixel(withLinks ? rewriteLinks(html, it.trackedLinks) : html, it.pixelUrl);
    try {
      await openCompose({ toRecipients: [it.recipient], subject, htmlBody: body });
      result.opened++;
    } catch (e) {
      result.failed.push({ recipient: it.recipient, error: e instanceof Error ? e.message : String(e) });
    }
    onProgress?.(result.opened + result.failed.length, batch.items.length);
    await pause(350); // give Outlook time to open each window
  }
  return result;
}
