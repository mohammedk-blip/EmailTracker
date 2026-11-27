/* global Office */
import { registerMessage } from "./api";
import { apiOrigin, type TrackerSettings } from "./config";
import {
  composeItem,
  getAllRecipients,
  getBodyHtml,
  getBodyType,
  getSession,
  getSubject,
  senderEmail,
  setBodyHtml,
  setSession,
  SESSION_ID,
  SESSION_TRACK,
} from "./mailbox";
import { appendPixel, extractLinks, generateTrackingId, rewriteLinks, stripTrackingPixels } from "./tracking";

export type TrackOutcome =
  | { tracked: true; id: string; linksTracked: number }
  | { tracked: false; reason: string };

/** Per-email toggle (task pane) wins; otherwise the user's default. */
export async function shouldTrack(item: Office.MessageCompose, s: TrackerSettings): Promise<boolean> {
  const v = await getSession(item, SESSION_TRACK);
  if (v === "1") return true;
  if (v === "0") return false;
  return s.trackByDefault;
}

/**
 * Registers the message with the backend and writes the pixel (and optionally
 * tracked links) into the HTML body. Safe to call more than once on the same
 * draft: the id is kept in sessionData, old pixels are stripped first, and the
 * backend upserts by id.
 */
export async function applyTracking(
  s: TrackerSettings,
  source: "onsend" | "manual",
): Promise<TrackOutcome> {
  if (!s.apiKey) return { tracked: false, reason: "no API key configured" };
  const item = composeItem();

  if ((await getBodyType(item)) !== Office.CoercionType.Html) {
    return { tracked: false, reason: "plain-text email (pixels need HTML)" };
  }

  const id = (await getSession(item, SESSION_ID)) || generateTrackingId();
  const origin = apiOrigin(s);
  const [rawHtml, subject, recipients] = await Promise.all([getBodyHtml(item), getSubject(item), getAllRecipients(item)]);
  let html = stripTrackingPixels(rawHtml, origin);
  const links = s.trackLinks ? extractLinks(html, origin) : [];

  const reg = await registerMessage(s, {
    id,
    subject,
    recipients,
    sender: senderEmail(),
    sentAt: Date.now(),
    source,
    links,
  });

  if (s.trackLinks) html = rewriteLinks(html, reg.trackedLinks);
  html = appendPixel(html, reg.pixelUrl);
  await setBodyHtml(item, html);
  await setSession(item, SESSION_ID, id).catch(() => undefined);
  return { tracked: true, id, linksTracked: Object.keys(reg.trackedLinks).length };
}
