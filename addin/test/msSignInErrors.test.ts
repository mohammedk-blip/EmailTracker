import { describe, expect, it, vi } from "vitest";

vi.mock("../src/shared/api", () => ({ authConfig: vi.fn(), microsoftSignIn: vi.fn(), signOutSession: vi.fn() }));
vi.mock("../src/shared/config", () => ({ inOutlook: () => false }));
vi.mock("@azure/msal-browser", () => ({
  createStandardPublicClientApplication: async () => ({ loginPopup: async () => { throw thrown; } }),
}));

let thrown: unknown;
import { errorText, signInWithMicrosoft } from "../src/shared/msSignIn";

const S = { apiUrl: "https://t.test", apiKey: "", trackByDefault: true, trackLinks: false, trackOnMobile: false, mobileSignatureHtml: "" };
const fail = async (e: unknown) => {
  thrown = e;
  (globalThis as any).window = { location: { origin: "https://a.test" } };
  return signInWithMicrosoft(S, "cid", "x").then(() => "", (err: Error) => err.message);
};

describe("sign-in error messages", () => {
  it("is never blank", async () => {
    for (const e of [new Error(""), new Error(), {}, "", null, undefined]) {
      const m = await fail(e);
      expect(m.length, String(e)).toBeGreaterThan(20);
      expect(m).toMatch(/Microsoft sign-in failed/);
    }
  });

  it("includes what Microsoft's library said", async () => {
    const e = Object.assign(new Error(""), { name: "NestedAppAuthError", errorCode: "network_error", subError: "bridge_unavailable" });
    expect(await fail(e)).toContain("NestedAppAuthError · network_error · bridge_unavailable");
    expect(errorText({ status: 500, errorMessage: "boom" })).toBe("boom · 500");
  });

  it("explains organisation approval", async () => {
    const e = Object.assign(new Error("AADSTS90094: The grant requires admin permission."), { errorCode: "invalid_grant" });
    expect(await fail(e)).toMatch(/organisation needs to approve Email Tracker/);
    expect(await fail({ errorCode: "consent_required" })).toMatch(/organisation needs to approve/);
  });

  it("keeps the known clear messages", async () => {
    expect(await fail({ errorCode: "user_cancelled" })).toBe("Sign-in was cancelled.");
    expect(await fail(Object.assign(new Error("x"), { body: '{"error":"domain_not_allowed"}' }))).toMatch(/allowed domains/);
  });
});
