/* global Office, console */
/**
 * Event handlers and add-in command functions.
 *
 * This single file is bundled to launchevent.js. Classic Outlook on Windows
 * loads it directly in a JavaScript-only runtime (no DOM, no Office.onReady),
 * and every other client loads it through commands.html. Keep it free of DOM
 * APIs and never let tracking failures block sending.
 */
import { pixelTag, generateTrackingId } from "../shared/tracking";
import { loadSettings } from "../shared/config";
import { registerMessage, updateMessage } from "../shared/api";
import { applyTracking, shouldTrack } from "../shared/trackFlow";
import {
  composeItem,
  getAllRecipients,
  getSession,
  getSubject,
  notify,
  senderEmail,
  setSession,
  SESSION_ID,
  SESSION_TRACK,
} from "../shared/mailbox";

const NOTICE = "trackerNotice";

/** Desktop + web (Mailbox 1.12): runs when the user clicks Send. */
async function onMessageSendHandler(event: Office.AddinCommands.Event) {
  try {
    const s = loadSettings();
    if (s.apiKey && (await shouldTrack(composeItem(), s))) {
      const r = await applyTracking(s, "onsend");
      if (!r.tracked) console.log(`Email Tracker: not tracked (${r.reason})`);
    }
  } catch (e) {
    // Never stop someone sending mail because tracking failed.
    console.error("Email Tracker: on-send tracking failed", e);
  } finally {
    event.completed({ allowEvent: true });
  }
}

/**
 * Outlook mobile (Android/iOS 4.2352+): runs when a new message, reply or
 * forward is created. Mobile can't edit the body (body.setAsync is not
 * supported there), but it can set the signature, so the pixel goes in the
 * signature. The message is registered now; send time is unknown on mobile.
 */
async function onNewMessageComposeHandler(event: Office.AddinCommands.Event) {
  try {
    const s = loadSettings();
    if (s.apiKey && s.trackOnMobile) {
      const item = composeItem();
      const id = generateTrackingId();
      const reg = await registerMessage(s, {
        id,
        subject: "",
        recipients: [],
        sender: senderEmail(),
        sentAt: Date.now(),
        source: "mobile-compose",
      });
      await new Promise<void>((resolve, reject) =>
        item.body.setSignatureAsync(
          (s.mobileSignatureHtml || "") + pixelTag(reg.pixelUrl),
          { coercionType: Office.CoercionType.Html },
          (r) => (r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(r.error)),
        ),
      );
      await setSession(item, SESSION_ID, id).catch(() => undefined);
    }
  } catch (e) {
    console.error("Email Tracker: mobile compose tracking failed", e);
  } finally {
    event.completed();
  }
}

/** Outlook mobile (4.2425+): fills in recipients/subject for a message registered at compose time. */
async function onMessageRecipientsChangedHandler(event: Office.AddinCommands.Event) {
  try {
    const s = loadSettings();
    const item = composeItem();
    const id = await getSession(item, SESSION_ID);
    if (s.apiKey && id) {
      const [recipients, subject] = await Promise.all([getAllRecipients(item), getSubject(item)]);
      // Recipients are usually filled in last, so this is our best estimate of send time on mobile.
      await updateMessage(s, id, { recipients, subject, sentAt: Date.now() });
    }
  } catch (e) {
    console.error("Email Tracker: recipient update failed", e);
  } finally {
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
Office.actions.associate("trackThisEmail", trackThisEmail);
