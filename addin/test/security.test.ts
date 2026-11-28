// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { scrubDiagnostics } from "../src/shared/api";
import { validApiUrl } from "../src/shared/config";
import { pixelTag, rewriteLinks } from "../src/shared/tracking";

describe("diagnostics never carry recipients, subjects' addresses or deal names", () => {
  it("replaces every address and redacts deal and signature paths, keeping only the mailbox the add-in runs in", () => {
    const out = scrubDiagnostics({
      handler: "onMessageRecipientsChanged",
      outcome: "counsel@lawfirm.com is on your never-track list",
      trace: ["5ms from me@firm.test", "9ms start fetch GET /deals/Project%20Falcon", "12ms start fetch PUT /signatures/me%40firm.test", 'x {"to":["a.b+c@client.co.uk"]}'],
      client: { mailbox: "me@firm.test", host: "Outlook" },
      nested: [{ note: "ask ana@client.com" }],
    }) as any;
    const flat = JSON.stringify({ ...out, client: { ...out.client, mailbox: "" } });
    expect(flat).not.toContain("@");
    expect(flat).not.toContain("Falcon");
    expect(out.outcome).toBe("[address] is on your never-track list");
    expect(out.trace[1]).toBe("9ms start fetch GET /deals/[redacted]");
    expect(out.trace[2]).toBe("12ms start fetch PUT /signatures/[redacted]");
    expect(out.client.mailbox).toBe("me@firm.test");
    expect(out.handler).toBe("onMessageRecipientsChanged");
  });
});

describe("the tracker address", () => {
  it("must be https, except a tracker on this computer", () => {
    for (const ok of ["https://tracker.example.com", "https://t.example.com:8443/", "http://localhost:8787", "http://127.0.0.1:8787"]) expect(validApiUrl(ok), ok).toBe(true);
    for (const bad of ["http://tracker.example.com", "http://localhost.evil.example", "ftp://x", "javascript:alert(1)", "https://user:pw@tracker.example.com", "tracker.example.com", ""]) {
      expect(validApiUrl(bad), bad).toBe(false);
    }
  });
});

describe("what goes into outgoing emails", () => {
  it("only a plain tracker image address is accepted for the pixel", () => {
    expect(pixelTag("https://t.example.com/o/abcdefghij0123456789.gif")).toContain('src="https://t.example.com/o/abcdefghij0123456789.gif"');
    for (const bad of ['https://t.example.com/o/abcdefghij0123456789.gif" onerror="x', "https://t.example.com/o/x.gif", "https://t.example.com/evil.js", '"><a href="https://phish.example">click</a>', "data:text/html,x"]) {
      expect(() => pixelTag(bad), bad).toThrow();
    }
  });

  it("link rewriting ignores prototype names and can't break out of a quoted link", () => {
    const body = '<a href="toString">a</a><a href="constructor">b</a><a href="__proto__">c</a>';
    expect(rewriteLinks(body, {})).toBe(body);
    const out = rewriteLinks("<a href='https://x.test/?a=&#39;b'>q</a>", { "https://x.test/?a='b": "https://t.test/l/1?u=x'y&s=sig" });
    expect(out).toBe("<a href='https://t.test/l/1?u=x&#39;y&amp;s=sig'>q</a>");
  });
});
