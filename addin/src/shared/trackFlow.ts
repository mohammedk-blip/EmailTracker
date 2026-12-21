/* global Office */
import { registerMessage } from "./api";
import { ownOrigins, type TrackerSettings } from "./config";
import {
  composeItem,
  getAllRecipients,
  getBodyHtml,
  getBodyType,
  getFromAddress,
  getSession,
  getSubject,
  setBodyHtml,
  setSession,
  SESSION_ID,
  SESSION_LINKS,
  SESSION_TAG,
  SESSION_TRACK,
} from "./mailbox";
import { appendPixel, extractLinks, extractTrackingIds, generateTrackingId, rewriteLinks, stripTrackingPixels } from "./tracking";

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

/** Per-email "track links" switch wins; otherwise the mailbox default. */
export async function shouldTrackLinks(item: Office.MessageCompose, s: TrackerSettings): Promise<boolean> {
  const v = await getSession(item, SESSION_LINKS);
  if (v === "1") return true;
  if (v === "0") return false;
  return s.trackLinks;
}

/**
 * Registers the message with the backend and writes the pixel (and optionally
 * tracked links) into the HTML body. Safe to call more than once on the same
 * draft: the id is kept in sessionData, old pixels are stripped first, and the
 * backend upserts by id.
 */
export async function applyTracking(s: TrackerSettings, source: "onsend" | "manual"): Promise<TrackOutcome> {
  if (!s.apiKey) return { tracked: false, reason: "no API key configured" };
  const item = composeItem();

  if ((await getBodyType(item)) !== Office.CoercionType.Html) {
    return { tracked: false, reason: "plain-text email (pixels need HTML)" };
  }

  const sessionId = await getSession(item, SESSION_ID);
  const id = sessionId && sessionId !== "blocked" ? sessionId : generateTrackingId();
  const origins = ownOrigins(s);
  const [rawHtml, subject, recipients, from, tag, withLinks] = await Promise.all([
    getBodyHtml(item),
    getSubject(item),
    getAllRecipients(item),
    getFromAddress(item),
    getSession(item, SESSION_TAG),
    shouldTrackLinks(item, s),
  ]);
  // Pixels already in the body: quoted from earlier mail, or pre-inserted for an individual copy.
  const candidateIds = extractTrackingIds(rawHtml, origins).filter((c) => c !== id);
  let html = stripTrackingPixels(rawHtml, origins);
  const links = withLinks ? extractLinks(html, origins) : [];

  const reg = await registerMessage(s, {
    id,
    subject,
    recipients,
    sender: from,
    sentAt: Date.now(),
    source,
    links,
    tag: tag || undefined,
    candidateIds,
  });

  if (reg.tracked === false) {
    // Never-track recipient, or colleagues only: make sure no pixel of ours stays in the email.
    if (html !== rawHtml) await setBodyHtml(item, html);
    if (reg.reason === "internal") return { tracked: false, reason: "it goes only to colleagues (change this in Settings)" };
    return { tracked: false, reason: `${(reg.matched ?? []).join(", ") || "a recipient"} is on your never-track list` };
  }

  if (withLinks) html = rewriteLinks(html, reg.trackedLinks);
  html = appendPixel(html, reg.pixelUrl);
  await setBodyHtml(item, html);
  await setSession(item, SESSION_ID, reg.id).catch(() => undefined);
  return { tracked: true, id: reg.id, linksTracked: Object.keys(reg.trackedLinks).length };
}
