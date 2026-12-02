/**
 * auth-dialog.html: the fallback sign-in window, opened by the Outlook pane with Office's dialog
 * API when Outlook's built-in sign-in (nested app authentication) fails on a computer.
 *
 * It does an ordinary Microsoft sign-in by redirect: this page sends the window to Microsoft,
 * Microsoft returns to auth-redirect.html, which hands the answer back to this page, and this page
 * passes the ID token to the pane with messageParent. Only the ID token (name and email) is sent.
 */
/* global Office, document, window */
import { createStandardPublicClientApplication } from "@azure/msal-browser";

const SCOPES = ["openid", "profile"];
const AUTHORITY = "https://login.microsoftonline.com/organizations";
const CLIENT_ID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function say(text: string) {
  const el = document.getElementById("status");
  if (el) el.textContent = text;
}

function reply(message: { idToken?: string; error?: string }) {
  try {
    Office.context.ui.messageParent(JSON.stringify(message));
  } catch {
    say(message.idToken ? "Signed in. You can close this window." : `Sign-in failed: ${message.error ?? "unknown error"}. Close this window and try again.`);
  }
}

async function run() {
  const params = new URLSearchParams(window.location.search);
  // The client id is remembered across the trip to Microsoft (the return URL has no query).
  const fromQuery = params.get("cid") ?? "";
  if (CLIENT_ID_RE.test(fromQuery)) window.sessionStorage.setItem("et.cid", fromQuery);
  const clientId = window.sessionStorage.getItem("et.cid") ?? "";
  if (!CLIENT_ID_RE.test(clientId)) return reply({ error: "missing_client_id" });

  const pca = await createStandardPublicClientApplication({
    auth: { clientId, authority: AUTHORITY, redirectUri: `${window.location.origin}/auth-redirect.html` },
    cache: { cacheLocation: "sessionStorage" },
  });
  const done = await pca.handleRedirectPromise();
  if (done?.idToken) {
    say("Signed in. Returning to Outlook…");
    return reply({ idToken: done.idToken });
  }
  say("Opening Microsoft sign-in…");
  await pca.loginRedirect({ scopes: SCOPES, prompt: "select_account" });
}

Office.onReady(() => {
  run().catch((e: unknown) => {
    const o = (e ?? {}) as { errorCode?: string; message?: string };
    reply({ error: [o.errorCode, o.message].filter(Boolean).join(": ").slice(0, 300) || "unknown error" });
  });
});
