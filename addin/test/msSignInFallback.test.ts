import { describe, expect, it, vi, beforeEach } from "vitest";

vi.mock("../src/shared/api", () => ({ authConfig: vi.fn(), microsoftSignIn: vi.fn(async (_s: unknown, idToken: string) => ({ token: "ets_x", created: true, user: {}, signedInAs: idToken })), signOutSession: vi.fn() }));
vi.mock("../src/shared/config", () => ({ inOutlook: () => true }));

let silent: () => Promise<{ idToken: string }>;
let popup: () => Promise<{ idToken: string }>;
vi.mock("@azure/msal-browser", () => ({
  createNestablePublicClientApplication: async () => ({ acquireTokenSilent: () => silent(), acquireTokenPopup: () => popup() }),
}));

import { signInWithMicrosoft } from "../src/shared/msSignIn";

type Handler = (arg: unknown) => void;
let dialogBehaviour: (handlers: Record<string, Handler>) => void;
let opened: string[] = [];
const closed = vi.fn();

beforeEach(() => {
  opened = [];
  closed.mockReset();
  (globalThis as any).window = { location: { origin: "https://addin.test" } };
  (globalThis as any).Office = {
    AsyncResultStatus: { Succeeded: "succeeded" },
    EventType: { DialogMessageReceived: "msg", DialogEventReceived: "evt" },
    context: {
      requirements: { isSetSupported: () => true },
      ui: {
        displayDialogAsync: (url: string, _o: unknown, cb: (r: unknown) => void) => {
          opened.push(url);
          const handlers: Record<string, Handler> = {};
          cb({ status: "succeeded", value: { close: closed, addEventHandler: (t: string, h: Handler) => (handlers[t] = h) } });
          dialogBehaviour(handlers);
        },
      },
    },
  };
});

const S = { apiUrl: "https://t.test", apiKey: "", trackByDefault: true, trackLinks: false, trackOnMobile: false, mobileSignatureHtml: "" };
const serverError = Object.assign(new Error(""), { name: "ServerError", errorCode: "" });

describe("Outlook sign-in fallback", () => {
  it("uses Outlook's own sign-in when it works, without opening a window", async () => {
    silent = async () => ({ idToken: "tok-silent" });
    const r = await signInWithMicrosoft(S, "11111111-2222-3333-4444-555555555555", "x");
    expect(r.settings.apiKey).toBe("ets_x");
    expect(opened).toEqual([]);
  });

  it("opens the sign-in window when Outlook's sign-in fails with ServerError, and uses its token", async () => {
    silent = async () => { throw serverError; };
    popup = async () => { throw serverError; };
    dialogBehaviour = (h) => h.msg({ message: JSON.stringify({ idToken: "tok-dialog" }) });
    const r = await signInWithMicrosoft(S, "11111111-2222-3333-4444-555555555555", "x");
    expect(opened).toEqual(["https://addin.test/auth-dialog.html?cid=11111111-2222-3333-4444-555555555555"]);
    expect(r.result.signedInAs).toBe("tok-dialog");
    expect(closed).toHaveBeenCalled();
  });

  it("does not open the window when the person cancelled Outlook's prompt", async () => {
    silent = async () => { throw serverError; };
    popup = async () => { throw { errorCode: "user_cancelled" }; };
    await expect(signInWithMicrosoft(S, "c", "x")).rejects.toThrow("Sign-in was cancelled.");
    expect(opened).toEqual([]);
  });

  it("reports a closed window as cancelled and a window error with both causes", async () => {
    silent = async () => { throw serverError; };
    popup = async () => { throw serverError; };
    dialogBehaviour = (h) => h.evt({ error: 12006 });
    await expect(signInWithMicrosoft(S, "c", "x")).rejects.toThrow("Sign-in was cancelled.");
    dialogBehaviour = (h) => h.msg({ message: JSON.stringify({ error: "AADSTS50020: user not in tenant" }) });
    await expect(signInWithMicrosoft(S, "c", "x")).rejects.toThrow(/AADSTS50020.*Outlook's own sign-in: ServerError/);
  });
});
