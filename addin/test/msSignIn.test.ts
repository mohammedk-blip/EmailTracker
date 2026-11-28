// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { TrackerSettings } from "../src/shared/config";

const S: TrackerSettings = { apiUrl: "https://tracker.example/", apiKey: "", trackByDefault: true, trackLinks: false, trackOnMobile: false, mobileSignatureHtml: "" };

const silent = vi.fn();
const popup = vi.fn();
const loginPopup = vi.fn();
const nestable = vi.fn(async () => ({ acquireTokenSilent: silent, acquireTokenPopup: popup }));
const standard = vi.fn(async () => ({ loginPopup }));
vi.mock("@azure/msal-browser", () => ({ createNestablePublicClientApplication: nestable, createStandardPublicClientApplication: standard }));

let fetchMock: ReturnType<typeof vi.fn>;
const lastCall = () => fetchMock.mock.calls[fetchMock.mock.calls.length - 1] as [string, RequestInit];
const reply = (status: number, body: unknown) => fetchMock.mockResolvedValueOnce(new Response(JSON.stringify(body), { status }));
const USER = { id: "u_1", name: "Ana", email: "ana@firm.test", role: "member", settings: {} };

function outlook(naa: boolean) {
  vi.stubGlobal("Office", { context: { mailbox: {}, requirements: { isSetSupported: (n: string) => naa && n === "NestedAppAuth" } } });
}

beforeEach(() => {
  fetchMock = vi.fn();
  vi.stubGlobal("fetch", fetchMock);
  [silent, popup, loginPopup, nestable, standard].forEach((f) => f.mockClear());
});
afterEach(() => vi.unstubAllGlobals());

describe("Sign in with Microsoft (client)", () => {
  it("reads whether the tracker offers it, without sending a key", async () => {
    const { microsoftClientId } = await import("../src/shared/msSignIn");
    reply(200, { microsoft: { clientId: "cid" } });
    expect(await microsoftClientId({ ...S, apiKey: "secret-key" })).toBe("cid");
    expect(lastCall()[0]).toBe("https://tracker.example/auth/config");
    expect((lastCall()[1].headers as Record<string, string>).Authorization).toBeUndefined();
    reply(200, { microsoft: null });
    expect(await microsoftClientId(S)).toBeNull();
    fetchMock.mockRejectedValueOnce(new Error("offline"));
    expect(await microsoftClientId(S)).toBeNull();
  });

  it("inside Outlook uses the account Outlook is signed in with and stores the session in place of the key", async () => {
    outlook(true);
    const { signInWithMicrosoft, isSession } = await import("../src/shared/msSignIn");
    silent.mockResolvedValueOnce({ idToken: "id.token.x" });
    reply(201, { token: "ets_abc", created: true, user: USER, signedInAs: "ana@firm.test" });
    const r = await signInWithMicrosoft(S, "cid", "Outlook · ana@firm.test");
    expect(nestable).toHaveBeenCalledWith({ auth: { clientId: "cid", authority: "https://login.microsoftonline.com/organizations" } });
    expect(popup).not.toHaveBeenCalled();
    expect(lastCall()[0]).toBe("https://tracker.example/auth/microsoft");
    expect(JSON.parse(lastCall()[1].body as string)).toEqual({ idToken: "id.token.x", label: "Outlook · ana@firm.test" });
    expect(r.settings.apiKey).toBe("ets_abc");
    expect(isSession(r.settings)).toBe(true);
    expect(isSession({ ...S, apiKey: "etk_key" })).toBe(false);
  });

  it("falls back to Outlook's account prompt when a silent sign-in isn't possible", async () => {
    outlook(true);
    const { signInWithMicrosoft } = await import("../src/shared/msSignIn");
    silent.mockRejectedValueOnce(Object.assign(new Error("x"), { errorCode: "interaction_required" }));
    popup.mockResolvedValueOnce({ idToken: "id.token.y" });
    reply(200, { token: "ets_def", created: false, user: USER, signedInAs: "ana@firm.test" });
    expect((await signInWithMicrosoft(S, "cid", "l")).settings.apiKey).toBe("ets_def");
    expect(popup).toHaveBeenCalledTimes(1);
  });

  it("sends the saved key along when linking, so the Microsoft account joins that account", async () => {
    outlook(true);
    const { signInWithMicrosoft } = await import("../src/shared/msSignIn");
    silent.mockResolvedValueOnce({ idToken: "t" });
    reply(200, { token: "ets_link", created: false, user: { ...USER, id: "owner" }, signedInAs: "boss@firm.test" });
    await signInWithMicrosoft({ ...S, apiKey: "etk_owner_key" }, "cid", "l");
    expect((lastCall()[1].headers as Record<string, string>).Authorization).toBe("Bearer etk_owner_key");
  });

  it("explains an Outlook that can't do it, a refused domain and a blocked pop-up in plain words", async () => {
    const { signInWithMicrosoft } = await import("../src/shared/msSignIn");
    outlook(false);
    await expect(signInWithMicrosoft(S, "cid", "l")).rejects.toThrow(/Sign in once in Outlook on the web/);
    expect(nestable).not.toHaveBeenCalled();

    outlook(true);
    silent.mockResolvedValueOnce({ idToken: "t" });
    reply(403, { error: "domain_not_allowed" });
    await expect(signInWithMicrosoft(S, "cid", "l")).rejects.toThrow(/allowed domains/);

    vi.stubGlobal("Office", undefined);
    loginPopup.mockRejectedValueOnce(Object.assign(new Error("See https://aka.ms/..."), { errorCode: "popup_window_error" }));
    await expect(signInWithMicrosoft(S, "cid", "Dashboard")).rejects.toThrow(/Allow pop-ups/);
    expect((standard.mock.calls as unknown as [{ auth: { redirectUri: string } }][])[0][0].auth.redirectUri).toBe(`${window.location.origin}/auth-redirect.html`);
    loginPopup.mockRejectedValueOnce(Object.assign(new Error("See link"), { errorCode: "user_cancelled" }));
    await expect(signInWithMicrosoft(S, "cid", "Dashboard")).rejects.toThrow(/cancelled/);
  });

  it("signing out ends the session on the tracker and forgets it locally, even offline", async () => {
    const { signOut } = await import("../src/shared/msSignIn");
    reply(200, { ok: true });
    expect((await signOut({ ...S, apiKey: "ets_abc" })).apiKey).toBe("");
    expect(lastCall()[0]).toBe("https://tracker.example/auth/signout");
    expect((lastCall()[1].headers as Record<string, string>).Authorization).toBe("Bearer ets_abc");
    fetchMock.mockRejectedValueOnce(new Error("offline"));
    expect((await signOut({ ...S, apiKey: "ets_abc" })).apiKey).toBe("");
  });
});
