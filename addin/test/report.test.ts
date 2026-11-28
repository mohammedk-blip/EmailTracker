// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { describeError, paneInfo, reportPaneError, resetReportLimits } from "../src/shared/report";
import type { TrackerSettings } from "../src/shared/config";

const S: TrackerSettings = { apiUrl: "https://tracker.example/", apiKey: "k", trackByDefault: true, trackLinks: false, trackOnMobile: false, mobileSignatureHtml: "" };
let fetchMock: ReturnType<typeof vi.fn>;
const sentBodies = () => fetchMock.mock.calls.map((c) => JSON.parse((c[1] as RequestInit).body as string));

beforeEach(() => {
  resetReportLimits();
  fetchMock = vi.fn(() => Promise.resolve(new Response(null, { status: 204 })));
  vi.stubGlobal("fetch", fetchMock);
});
afterEach(() => {
  vi.unstubAllGlobals();
});

describe("reportPaneError", () => {
  it("posts the error, where it happened and the client to /diag", () => {
    reportPaneError("compose.individual.openDraft", new TypeError("n.displayNewMessageForm is not a function"), { index: 0 }, S);
    expect(fetchMock).toHaveBeenCalledTimes(1);
    expect(fetchMock.mock.calls[0][0]).toBe("https://tracker.example/diag");
    const body = sentBodies()[0];
    expect(body.handler).toBe("pane-error");
    expect(body.where).toBe("compose.individual.openDraft");
    expect(body.error.message).toBe("n.displayNewMessageForm is not a function");
    expect(body.error.name).toBe("TypeError");
    expect(body.index).toBe(0);
    expect(body.client.surface).toBe("dashboard"); // no Outlook in this test
    expect(Array.isArray(body.trace)).toBe(true);
  });

  it("does not repeat the same error within a minute, but reports a different one", () => {
    reportPaneError("push.enable", new Error("Notifications were not allowed."), {}, S);
    reportPaneError("push.enable", new Error("Notifications were not allowed."), {}, S);
    reportPaneError("push.enable", new Error("Something else"), {}, S);
    expect(fetchMock).toHaveBeenCalledTimes(2);
  });

  it("stops after a fixed number of reports per page", () => {
    for (let i = 0; i < 60; i++) reportPaneError("load", new Error(`e${i}`), {}, S);
    expect(fetchMock).toHaveBeenCalledTimes(25);
  });

  it("honours the diagnostics switch and needs an API key", () => {
    reportPaneError("x", new Error("a"), {}, { ...S, diagnostics: false });
    reportPaneError("x", new Error("b"), {}, { ...S, apiKey: "" });
    expect(fetchMock).not.toHaveBeenCalled();
  });

  it("never throws, even if sending fails", () => {
    vi.stubGlobal("fetch", () => {
      throw new Error("offline");
    });
    expect(() => reportPaneError("x", new Error("a"), {}, S)).not.toThrow();
  });
});

describe("describeError", () => {
  it("reads Office.js style error objects", () => {
    expect(describeError({ name: "GenericResponseError", message: "The operation failed.", code: 9020 })).toEqual({
      message: "The operation failed.",
      name: "GenericResponseError 9020",
    });
  });
  it("handles strings and odd values", () => {
    expect(describeError("boom").message).toBe("boom");
    expect(describeError(undefined).message).toBe("undefined");
    expect(describeError({ a: 1 }).message).toBe('{"a":1}');
  });
});

describe("paneInfo", () => {
  it("says which compose-window functions Outlook offers", () => {
    vi.stubGlobal("Office", {
      context: {
        diagnostics: { host: "Outlook", platform: "OfficeOnline", version: "sim" },
        requirements: { isSetSupported: (_: string, v: string) => v !== "1.13" },
        mailbox: { userProfile: { emailAddress: "mo@example.com" }, item: { to: { getAsync() {} } } },
      },
    });
    const info = paneInfo() as { surface: string; sets: string; api: Record<string, string> };
    expect(info.surface).toBe("pane-compose");
    expect(info.sets).toBe("1.6,1.9,1.10,1.11,1.12");
    expect(info.api.displayNewMessageForm).toBe("undefined");
    expect(info.api.displayNewMessageFormAsync).toBe("undefined");
  });
});
