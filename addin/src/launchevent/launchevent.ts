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
  SESSION_TRACK,
} from "../shared/mailbox";

const NOTICE = "trackerNotice";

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
async function onNewMessageComposeHandler(event: Office.AddinCommands.Event) {
  if (MOBILE_DISABLED) return event.completed();
  mark("onNewMessageCompose start");
  const s = loadSettings();
  sendDiagnostics(s, { handler: "onNewMessageCompose", stage: "start", trace, client: clientInfo() });
  let outcome = !s.apiKey ? "no api key" : !s.trackOnMobile ? "mobile tracking is off in Settings" : "started";
  try {
    if (s.apiKey && s.trackOnMobile) {
      const item = composeItem();
      const id = generateTrackingId();
      const from = await getFromAddress(item);
      mark(`from ${from}`);
      const reg = await registerMessage(s, {
        id,
        subject: "",
        recipients: [],
        sender: from,
        sentAt: Date.now(),
        source: "mobile-compose",
      });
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
      mark(`start body.setSignatureAsync (${sig.length} chars, custom signature ${s.mobileSignatureHtml ? "set" : "EMPTY"})`);
      sendDiagnostics(s, { handler: "onNewMessageCompose", stage: "before setSignatureAsync", trace, client: clientInfo() });
      await new Promise<void>((resolve, reject) =>
        item.body.setSignatureAsync(sig, { coercionType: Office.CoercionType.Html }, (r) => {
          mark(`setSignatureAsync -> ${r.status}${r.error ? ` (${r.error.name}: ${r.error.message})` : ""}`);
          return r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error);
        }),
      );
      await setSession(item, SESSION_ID, id).catch(() => undefined);
      outcome = `tracked ${id}`;
    }
  } catch (e) {
    console.error("Email Tracker: mobile compose tracking failed", e);
    outcome = `error: ${e instanceof Error ? e.message : String(e)}`.slice(0, 300);
  } finally {
    mark(`complete (${outcome})`);
    sendDiagnostics(s, { handler: "onNewMessageCompose", outcome, trace, client: clientInfo() });
    event.completed();
  }
}

/** Outlook mobile (4.2425+): fills in recipients/subject for a message registered at compose time. */
async function onMessageRecipientsChangedHandler(event: Office.AddinCommands.Event) {
  if (MOBILE_DISABLED) return event.completed();
  mark("onMessageRecipientsChanged start");
  sendDiagnostics(loadSettings(), { handler: "onMessageRecipientsChanged", stage: "start", trace, client: clientInfo() });
  let outcome = "started";
  try {
    const s = loadSettings();
    const item = composeItem();
    const id = await getSession(item, SESSION_ID);
    if (s.apiKey && id) {
      const [recipients, subject] = await Promise.all([getAllRecipients(item), getSubject(item)]);
      mark(`recipients=${JSON.stringify(recipients)} subject=${JSON.stringify(subject)}`);
      // Recipients are usually filled in last, so this is our best estimate of send time on mobile.
      await updateMessage(s, id, { recipients, subject, sentAt: Date.now() });
      outcome = `updated ${id}`;
    } else outcome = id ? "no api key" : "no tracking id on this draft";
  } catch (e) {
    console.error("Email Tracker: recipient update failed", e);
    outcome = `error: ${e instanceof Error ? e.message : String(e)}`.slice(0, 300);
  } finally {
    sendDiagnostics(loadSettings(), { handler: "onMessageRecipientsChanged", outcome, trace, client: clientInfo() });
    event.completed();
  }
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
 * Outlook mobile (4.2502+) and desktop: the user switched the From account
 * (e.g. composing from a unified inbox). Swap in that account's signature and
 * update the tracked message's sender. The pixel (tracking id) stays the same.
 */
async function onMessageFromChangedHandler(event: Office.AddinCommands.Event) {
  if (MOBILE_DISABLED) return event.completed();
  mark("onMessageFromChanged start");
  const s = loadSettings();
  let outcome = "started";
  try {
    const item = composeItem();
    const id = await getSession(item, SESSION_ID);
    if (!s.apiKey || !s.trackOnMobile || !id) {
      outcome = !id ? "no tracking id on this draft" : "tracking off";
    } else {
      const from = await getFromAddress(item);
      mark(`from ${from}`);
      const [stored] = await Promise.all([
        from ? getSignature(s, from).catch(() => null) : Promise.resolve(null),
        from ? updateMessage(s, id, { sender: from }).catch(() => undefined) : Promise.resolve(undefined),
      ]);
      const sig = pickSignature(s, from, stored) + pixelTag(`${apiOrigin(s)}/o/${id}.gif`);
      await new Promise<void>((resolve, reject) =>
        item.body.setSignatureAsync(sig, { coercionType: Office.CoercionType.Html }, (r) => {
          mark(`setSignatureAsync -> ${r.status}`);
          return r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error);
        }),
      );
      outcome = `signature updated for ${from}`;
    }
  } catch (e) {
    outcome = `error: ${e instanceof Error ? e.message : String(e)}`.slice(0, 300);
  } finally {
    sendDiagnostics(s, { handler: "onMessageFromChanged", outcome, trace, client: clientInfo() });
    event.completed();
  }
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
