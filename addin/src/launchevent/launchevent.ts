/* global Office, console */
/**
 * Event handlers and add-in command functions.
 *
 * This single file is bundled to launchevent.js. Classic Outlook on Windows
 * loads it directly in a JavaScript-only runtime (no DOM, no Office.onReady),
 * and every other client loads it through commands.html. Keep it free of DOM
 * APIs and never let tracking failures block sending.
 */
import { pixelTag, generateTrackingId, signatureToHtml } from "../shared/tracking";
import { apiOrigin, loadSettings, type TrackerSettings } from "../shared/config";
import { getSignature, registerMessage, sendDiagnostics, updateMessage } from "../shared/api";
import { applyTracking, shouldTrack } from "../shared/trackFlow";
import {
  composeItem,
  getAllRecipients,
  getFromAddress,
  getSession,
  getSubject,
  mark,
  notify,
  senderEmail,
  trace,
  setSession,
  SESSION_ID,
  SESSION_TRACK, resetTrace } from "../shared/mailbox";

const NOTICE = "trackerNotice";
/** sessionData marker: this draft has a never-track recipient, so it carries no pixel. */
const BLOCKED = "blocked";
const trackedId = (v: string | undefined) => (v && v !== BLOCKED ? v : undefined);

/**
 * Safety switch: when true, the mobile handlers (iOS/Android) return immediately
 * without touching the email, the signature or the network. Turned on while
 * investigating reports of Outlook mobile crashing. (Re-enabled with step beacons:
 * each mobile step is reported as it starts, so a crash shows the last step reached.)
 */
const MOBILE_DISABLED = false;

/** Hard limit for the whole on-send handler; after this the email is sent untracked. */
const ONSEND_BUDGET_MS = 15000;

function clientInfo(): Record<string, unknown> {
  try {
    const d = Office.context.diagnostics;
    return {
      mailbox: Office.context.mailbox?.userProfile?.emailAddress,
      host: d?.host,
      platform: d?.platform,
      version: d?.version,
      mailbox112: Office.context.requirements.isSetSupported("Mailbox", "1.12"),
    };
  } catch {
    return {};
  }
}

/** Desktop + web (Mailbox 1.12): runs when the user clicks Send. */
async function onMessageSendHandler(event: Office.AddinCommands.Event) {
  const started = Date.now();
  resetTrace();
  mark("onMessageSend start");
  let finished = false;
  let outcome = "unknown";
  const s = loadSettings();
  // Signal completion exactly once: whichever comes first, the work or the watchdog.
  const finish = (why: string) => {
    if (finished) return;
    finished = true;
    outcome = why;
    mark(`complete (${why})`);
    sendDiagnostics(s, { handler: "onMessageSend", outcome, ms: Date.now() - started, trace, client: clientInfo() });
    // Never stop someone sending mail because tracking failed or was slow.
    event.completed({ allowEvent: true });
  };
  const watchdog = setTimeout(() => finish("watchdog timeout"), ONSEND_BUDGET_MS);
  try {
    if (!s.apiKey) return finish("no api key");
    if (!(await shouldTrack(composeItem(), s))) return finish("tracking off for this email");
    const r = await applyTracking(s, "onsend");
    finish(r.tracked ? `tracked ${r.id}` : `not tracked: ${r.reason}`);
  } catch (e) {
    console.error("Email Tracker: on-send tracking failed", e);
    finish(`error: ${e instanceof Error ? e.message : String(e)}`.slice(0, 300));
  } finally {
    clearTimeout(watchdog);
  }
}

/**
 * Outlook mobile (Android/iOS 4.2352+): runs when a new message, reply or
 * forward is created. Mobile can't edit the body (body.setAsync is not
 * supported there), but it can set the signature, so the pixel goes in the
 * signature. The message is registered now; send time is unknown on mobile.
 */
/**
 * Registers a mobile draft and sets the From account's signature + pixel.
 * Used by OnNewMessageCompose, and as a fallback by OnMessageFromChanged /
 * OnMessageRecipientsChanged: Outlook on iOS doesn't fire OnNewMessageCompose when
 * composing from the "All accounts" (unified) inbox, so the first event that does
 * fire on a draft starts tracking.
 */
async function startMobileTracking(
  s: TrackerSettings,
  item: Office.MessageCompose,
  handler: string,
  extra: { subject?: string; recipients?: string[] } = {},
): Promise<string> {
  const id = generateTrackingId();
  const from = await getFromAddress(item);
  mark(`from ${from}`);
  const reg = await registerMessage(s, {
    id,
    subject: extra.subject ?? "",
    recipients: extra.recipients ?? [],
    sender: from,
    sentAt: Date.now(),
    source: "mobile-compose",
  });
  if (reg.tracked === false) {
    // A recipient is on the never-track list: keep the signature, add no pixel.
    mark(`never-track: ${(reg.matched ?? []).length} recipient(s) matched`);
    await setSignature(item, pickSignature(s, from, reg.signature));
    await setSession(item, SESSION_ID, BLOCKED).catch(() => undefined);
    return BLOCKED;
  }
  // Which kind of compose this is (new / reply / forward), for diagnostics.
  try {
    await new Promise<void>((resolve) => {
      const t = setTimeout(resolve, 2000);
      item.getComposeTypeAsync((r) => {
        clearTimeout(t);
        mark(`composeType ${r.status === Office.AsyncResultStatus.Succeeded ? JSON.stringify(r.value) : "unavailable"}`);
        resolve();
      });
    });
  } catch {
    mark("composeType threw");
  }
  // Signature saved on the tracker for this From address wins; else this mailbox's setting.
  const sig = pickSignature(s, from, reg.signature) + pixelTag(reg.pixelUrl);
  mark(`start body.setSignatureAsync (${sig.length} chars)`);
  sendDiagnostics(s, { handler, stage: "before setSignatureAsync", trace, client: clientInfo() });
  await setSignature(item, sig);
  await setSession(item, SESSION_ID, id).catch(() => undefined);
  return id;
}

function setSignature(item: Office.MessageCompose, html: string): Promise<void> {
  return new Promise<void>((resolve, reject) =>
    item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, (r) => {
      mark(`setSignatureAsync -> ${r.status}${r.error ? ` (${r.error.name}: ${r.error.message})` : ""}`);
      return r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error);
    }),
  );
}

/** Runs a mobile handler with consistent settings checks, diagnostics and completion. */
async function runMobileHandler(
  event: Office.AddinCommands.Event,
  handler: string,
  work: (s: TrackerSettings, item: Office.MessageCompose) => Promise<string>,
) {
  if (MOBILE_DISABLED) return event.completed();
  resetTrace();
  mark(`${handler} start`);
  const s = loadSettings();
  sendDiagnostics(s, { handler, stage: "start", trace, client: clientInfo() });
  let outcome = !s.apiKey ? "no api key" : !s.trackOnMobile ? "mobile tracking is off in Settings" : "started";
  try {
    if (s.apiKey && s.trackOnMobile) outcome = await work(s, composeItem());
  } catch (e) {
    console.error(`Email Tracker: ${handler} failed`, e);
    outcome = `error: ${e instanceof Error ? e.message : String(e)}`.slice(0, 300);
  } finally {
    mark(`complete (${outcome})`);
    sendDiagnostics(s, { handler, outcome, trace, client: clientInfo() });
    event.completed();
  }
}

/**
 * Outlook mobile (Android/iOS 4.2352+): a new message, reply or forward was created.
 * Mobile can't edit the body (body.setAsync isn't supported there) but it can set the
 * signature, so the pixel goes in the signature.
 */
function onNewMessageComposeHandler(event: Office.AddinCommands.Event) {
  return runMobileHandler(event, "onNewMessageCompose", async (s, item) => {
    const id = await startMobileTracking(s, item, "onNewMessageCompose");
    return id === BLOCKED ? "not tracked (never-track list)" : `tracked ${id}`;
  });
}

/** Outlook mobile (4.2425+): fill in recipients/subject; start tracking if not started yet. */
function onMessageRecipientsChangedHandler(event: Office.AddinCommands.Event) {
  return runMobileHandler(event, "onMessageRecipientsChanged", async (s, item) => {
    const [recipients, subject] = await Promise.all([getAllRecipients(item), getSubject(item)]);
    mark(`recipients=${recipients.length} subject=${subject ? "set" : "empty"}`);
    const id = trackedId(await getSession(item, SESSION_ID));
    if (!id) {
      // Not tracked yet (no compose event fired, e.g. All accounts inbox) or previously blocked
      // by the never-track list: (re)evaluate with the current recipients.
      const newId = await startMobileTracking(s, item, "onMessageRecipientsChanged", { recipients, subject });
      return newId === BLOCKED ? "not tracked (never-track list)" : `started tracking ${newId}`;
    }
    // Recipients are usually filled in last, so this is our best estimate of send time on mobile.
    const r = await updateMessage(s, id, { recipients, subject, sentAt: Date.now() });
    if (r.tracked === false) {
      // A never-track recipient was added: the backend dropped the message; remove the pixel.
      const from = await getFromAddress(item);
      await setSignature(item, pickSignature(s, from, from ? await getSignature(s, from).catch(() => null) : null));
      await setSession(item, SESSION_ID, BLOCKED).catch(() => undefined);
      return "tracking removed (never-track list)";
    }
    return `updated ${id}`;
  });
}

function pickSignature(s: TrackerSettings, from: string | undefined, stored: string | null | undefined): string {
  if (stored) {
    mark("signature: saved for this address");
    return stored;
  }
  const own = senderEmail();
  // The mailbox's own setting only applies when sending as that mailbox.
  if (!from || !own || from.toLowerCase() === own.toLowerCase()) {
    mark(`signature: mailbox setting (${s.mobileSignatureHtml ? "set" : "empty"})`);
    return signatureToHtml(s.mobileSignatureHtml || "");
  }
  mark("signature: none saved for this address");
  return "";
}

/**
 * Outlook mobile (4.2502+) and desktop: the user switched the From account.
 * Swap in that account's signature and update the tracked message's sender.
 * If the draft isn't tracked yet (no compose event fired), start tracking now.
 */
function onMessageFromChangedHandler(event: Office.AddinCommands.Event) {
  return runMobileHandler(event, "onMessageFromChanged", async (s, item) => {
    const raw = await getSession(item, SESSION_ID);
    const id = trackedId(raw);
    if (!id && raw !== BLOCKED) {
      const newId = await startMobileTracking(s, item, "onMessageFromChanged");
      return newId === BLOCKED ? "not tracked (never-track list)" : `started tracking ${newId} with the new From account's signature`;
    }
    const from = await getFromAddress(item);
    mark(`from ${from}`);
    const [stored, updated] = await Promise.all([
      from ? getSignature(s, from).catch(() => null) : Promise.resolve(null),
      from && id ? updateMessage(s, id, { sender: from }).catch(() => undefined) : Promise.resolve(undefined),
    ]);
    // A blocked draft gets the new account's signature too, still without a pixel.
    // The tracker says which address this sender's pixel uses (custom tracking domain); an older one doesn't.
    const pixelUrl = updated?.pixelUrl ?? `${apiOrigin(s)}/o/${id}.gif`;
    await setSignature(item, pickSignature(s, from, stored) + (id ? pixelTag(pixelUrl) : ""));
    return `signature updated for ${from}`;
  });
}

/** "Track this email" compose button (ExecuteFunction). */
async function trackThisEmail(event: Office.AddinCommands.Event) {
  const item = composeItem();
  try {
    const s = loadSettings();
    const r = await applyTracking(s, "manual");
    if (r.tracked) {
      await setSession(item, SESSION_TRACK, "1").catch(() => undefined);
      notify(item, NOTICE, r.linksTracked ? `Tracking added (${r.linksTracked} links tracked).` : "Tracking added to this email.");
    } else {
      notify(item, NOTICE, `Not tracked: ${r.reason}.`, true);
    }
  } catch (e) {
    notify(item, NOTICE, `Tracking failed: ${e instanceof Error ? e.message : String(e)}`, true);
  } finally {
    event.completed();
  }
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
Office.actions.associate("onMessageRecipientsChangedHandler", onMessageRecipientsChangedHandler);
Office.actions.associate("onMessageFromChangedHandler", onMessageFromChangedHandler);
Office.actions.associate("trackThisEmail", trackThisEmail);

// Diagnostics: report that the event runtime loaded at all. (Classic Outlook on
// Windows never calls Office.onReady in its JS-only runtime, so this is silent there.)
try {
  Office.onReady((info) => {
    if (MOBILE_DISABLED && (info?.platform === Office.PlatformType.iOS || info?.platform === Office.PlatformType.Android)) return;
    mark("runtime ready");
    sendDiagnostics(loadSettings(), { handler: "runtime-loaded", trace, client: clientInfo() });
  });
} catch {
  /* best-effort */
}
