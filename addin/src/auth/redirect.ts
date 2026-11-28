/**
 * The page Microsoft sends the sign-in pop-up back to (auth-redirect.html). It hands the result
 * to the dashboard window that opened it and does nothing else. It must be served from the
 * add-in's own origin, without a Cross-Origin-Opener-Policy header.
 */
import { broadcastResponseToMainFrame } from "@azure/msal-browser/redirect-bridge";

/* global console */
broadcastResponseToMainFrame().catch((error: unknown) => {
  console.error("Sign-in could not be handed back to the dashboard:", error);
});
