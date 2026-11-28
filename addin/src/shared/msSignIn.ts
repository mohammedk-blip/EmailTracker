/* global Office, window */
import { authConfig, microsoftSignIn, signOutSession, type MicrosoftSignInResult } from "./api";
import { inOutlook, type TrackerSettings } from "./config";

/**
 * "Sign in with Microsoft".
 *
 * Gets an ID token from Microsoft for the tracker's app registration and exchanges it at the
 * tracker for a session, which is then stored where the API key used to go. Inside Outlook this
 * uses the account Outlook is already signed in with (nested app authentication), so there is
 * normally nothing to type. On the dashboard it opens Microsoft's sign-in pop-up.
 *
 * Microsoft's library is loaded only when the button is pressed, so it never slows the pane or
 * the send-time handlers.
 */

const SCOPES = ["openid", "profile"];
const AUTHORITY = "https://login.microsoftonline.com/organizations";

/** Sessions start with this; API keys don't. */
export const isSession = (s: TrackerSettings): boolean => s.apiKey.startsWith("ets_");

export class SignInError extends Error {}

function nestedAuthSupported(): boolean {
  try {
    return Office.context.requirements.isSetSupported("NestedAppAuth", "1.1");
  } catch {
    return false;
  }
}

/** The client id if Microsoft sign-in is set up on this tracker, else null. */
export async function microsoftClientId(s: TrackerSettings): Promise<string | null> {
  try {
    return (await authConfig(s)).microsoft?.clientId ?? null;
  } catch {
    return null;
  }
}

async function idTokenInOutlook(clientId: string): Promise<string> {
  if (!nestedAuthSupported()) {
    throw new SignInError(
      "This version of Outlook can't sign in with Microsoft from the pane. Sign in once in Outlook on the web or the new Outlook: it carries over to this mailbox everywhere.",
    );
  }
  const { createNestablePublicClientApplication } = await import("@azure/msal-browser");
  const pca = await createNestablePublicClientApplication({ auth: { clientId, authority: AUTHORITY } });
  try {
    return (await pca.acquireTokenSilent({ scopes: SCOPES })).idToken;
  } catch {
    // First time, or Outlook wants the person to confirm: Outlook shows its own account prompt.
    return (await pca.acquireTokenPopup({ scopes: SCOPES })).idToken;
  }
}

async function idTokenOnDashboard(clientId: string): Promise<string> {
  const { createStandardPublicClientApplication } = await import("@azure/msal-browser");
  const pca = await createStandardPublicClientApplication({
    auth: { clientId, authority: AUTHORITY, redirectUri: `${window.location.origin}/auth-redirect.html` },
    cache: { cacheLocation: "sessionStorage" },
  });
  return (await pca.loginPopup({ scopes: SCOPES, prompt: "select_account" })).idToken;
}

function explain(e: unknown): Error {
  if (e instanceof SignInError) return e;
  const code = (e as { errorCode?: string } | null)?.errorCode ?? "";
  if (code === "user_cancelled") return new SignInError("Sign-in was cancelled.");
  if (code === "popup_window_error" || code === "empty_window_error")
    return new SignInError("The browser blocked the Microsoft sign-in window. Allow pop-ups for this page and try again.");
  const body = (e as { body?: string } | null)?.body ?? "";
  if (/domain_not_allowed/.test(body)) return new SignInError("Your organisation isn't on this tracker's list of allowed domains. Ask the person who runs Email Tracker.");
  if (/linked_to_another_account/.test(body)) return new SignInError("This Microsoft account already belongs to a different Email Tracker account.");
  if (/personal_account/.test(body)) return new SignInError("Personal Microsoft accounts can't be used. Sign in with your work account.");
  if (/microsoft_sign_in_not_set_up/.test(body)) return new SignInError("Sign in with Microsoft isn't set up on this tracker yet.");
  return e instanceof Error ? (code ? new Error(`Microsoft sign-in failed (${code}).`) : e) : new Error(String(e));
}

/**
 * Signs in (or, when a key or session is already saved, links this Microsoft account to it).
 * Returns the settings to save, with the session in place of the key.
 */
export async function signInWithMicrosoft(s: TrackerSettings, clientId: string, label: string): Promise<{ settings: TrackerSettings; result: MicrosoftSignInResult }> {
  try {
    const idToken = inOutlook() ? await idTokenInOutlook(clientId) : await idTokenOnDashboard(clientId);
    const result = await microsoftSignIn(s, idToken, label);
    return { settings: { ...s, apiKey: result.token }, result };
  } catch (e) {
    throw explain(e);
  }
}

/** Ends this session on the tracker and forgets it here. */
export async function signOut(s: TrackerSettings): Promise<TrackerSettings> {
  await signOutSession(s).catch(() => undefined);
  return { ...s, apiKey: "" };
}
