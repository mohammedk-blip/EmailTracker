import { createExecutionContext, env, waitOnExecutionContext } from "cloudflare:test";
import { beforeEach, describe, expect, it } from "vitest";
import worker, { purgeOld } from "../src/index";
import { classify } from "../src/classify";

const BASE = "https://track.test";
const AUTH = { Authorization: "Bearer test-key", "Content-Type": "application/json" };
const SENDER = { "CF-Connecting-IP": "203.0.113.10", "User-Agent": "SenderBrowser/1.0" };
const RECIPIENT_UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0 Safari/537.36";

async function call(path: string, init: RequestInit & { cf?: Record<string, unknown> } = {}) {
  const ctx = createExecutionContext();
  const res = await worker.fetch(new Request(BASE + path, init) as never, env, ctx);
  await waitOnExecutionContext(ctx);
  return res;
}

async function register(body: Record<string, unknown>) {
  return call("/messages", { method: "POST", headers: { ...AUTH, ...SENDER }, body: JSON.stringify(body) });
}

async function listOne(id: string) {
  const res = await call(`/messages/${id}`, { headers: { ...AUTH, ...SENDER } });
  return (await res.json()) as any;
}

const ID = "abcdefghij0123456789";

beforeEach(async () => {
  await env.DB.batch([
    env.DB.prepare("DELETE FROM opens"),
    env.DB.prepare("DELETE FROM clicks"),
    env.DB.prepare("DELETE FROM messages"),
    env.DB.prepare("DELETE FROM sender_fingerprints"),
    env.DB.prepare("DELETE FROM signatures"),
  ]);
});

describe("auth", () => {
  it("rejects missing or wrong API key", async () => {
    expect((await call("/messages")).status).toBe(401);
    expect((await call("/messages", { headers: { Authorization: "Bearer nope" } })).status).toBe(401);
  });

  it("answers CORS preflight for allowed origin only", async () => {
    const ok = await call("/messages", { method: "OPTIONS", headers: { Origin: "https://addin.test" } });
    expect(ok.status).toBe(204);
    expect(ok.headers.get("Access-Control-Allow-Origin")).toBe("https://addin.test");
    const bad = await call("/messages", { method: "OPTIONS", headers: { Origin: "https://evil.test" } });
    expect(bad.headers.get("Access-Control-Allow-Origin")).toBeNull();
  });
});

describe("POST /messages", () => {
  it("registers a message and returns pixel and signed links", async () => {
    const res = await register({
      id: ID,
      subject: "Hello",
      recipients: ["a@example.com"],
      sentAt: Date.now(),
      links: ["https://example.com/deck?x=1", "mailto:x@y.z"],
    });
    expect(res.status).toBe(201);
    const body = (await res.json()) as any;
    expect(body.pixelUrl).toBe(`${BASE}/o/${ID}.gif`);
    expect(Object.keys(body.trackedLinks)).toEqual(["https://example.com/deck?x=1"]);
    expect(body.trackedLinks["https://example.com/deck?x=1"]).toMatch(/^https:\/\/track\.test\/l\/.+&s=[0-9a-f]{32}$/);
  });

  it("validates id and recipients", async () => {
    expect((await register({ id: "short" })).status).toBe(400);
    expect((await register({ id: ID, recipients: "a@b.c" })).status).toBe(400);
  });

  it("is idempotent on the same id", async () => {
    await register({ id: ID, subject: "v1" });
    await register({ id: ID, subject: "v2" });
    expect((await listOne(ID)).subject).toBe("v2");
  });
});

describe("GET /o/:id.gif", () => {
  it("returns a no-cache 1x1 GIF even for unknown ids", async () => {
    const res = await call("/o/unknownunknownunknown.gif");
    expect(res.status).toBe(200);
    expect(res.headers.get("Content-Type")).toBe("image/gif");
    expect(res.headers.get("Cache-Control")).toContain("no-store");
    const bytes = new Uint8Array(await res.arrayBuffer());
    expect(String.fromCharCode(...bytes.slice(0, 6))).toBe("GIF89a");
  });

  it("logs a human open after the 10 second window", async () => {
    await register({ id: ID, sentAt: Date.now() - 60_000 });
    await call(`/o/${ID}.gif`, { headers: { "CF-Connecting-IP": "198.51.100.7", "User-Agent": RECIPIENT_UA } });
    const m = await listOne(ID);
    expect(m.summary.humanOpens).toBe(1);
    expect(m.status).toBe("opened");
    expect(m.opens[0].classification).toBe("human");
  });

  it("labels opens within 10 seconds of send as automated", async () => {
    await register({ id: ID, sentAt: Date.now() });
    await call(`/o/${ID}.gif`, { headers: { "CF-Connecting-IP": "198.51.100.7", "User-Agent": RECIPIENT_UA } });
    const m = await listOne(ID);
    expect(m.opens[0]).toMatchObject({ classification: "automated", reason: "too_soon_after_send" });
    expect(m.status).toBe("automated_only");
  });

  it("labels Apple MPP and Google proxy as automated", async () => {
    await register({ id: ID, sentAt: Date.now() - 60_000 });
    await call(`/o/${ID}.gif`, { headers: { "CF-Connecting-IP": "17.1.2.3", "User-Agent": "Mozilla/5.0" } });
    await call(`/o/${ID}.gif`, {
      headers: { "CF-Connecting-IP": "66.249.1.1", "User-Agent": "Mozilla/5.0 (Windows NT 5.1; rv:11.0) Gecko Firefox/11.0 (via ggpht.com GoogleImageProxy)" },
    });
    const m = await listOne(ID);
    expect(m.opens.map((o: any) => o.reason)).toEqual(["apple_mpp", "google_image_proxy"]);
    expect(m.summary.humanOpens).toBe(0);
  });

  it("ignores opens from the sender's IP or user agent", async () => {
    await register({ id: ID, sentAt: Date.now() - 60_000 });
    await call(`/o/${ID}.gif`, { headers: SENDER });
    await call(`/o/${ID}.gif`, { headers: { "CF-Connecting-IP": "203.0.113.10", "User-Agent": RECIPIENT_UA } });
    await call(`/o/${ID}.gif`, { headers: { "CF-Connecting-IP": "192.0.2.99", "User-Agent": "SenderBrowser/1.0" } });
    const m = await listOne(ID);
    expect(m.opens).toHaveLength(0);
    expect(m.summary.ignoredSenderOpens).toBe(3);
  });
});

describe("GET /l/:id", () => {
  it("logs the click and redirects to a signed URL", async () => {
    const reg = (await (await register({ id: ID, sentAt: Date.now() - 60_000, links: ["https://example.com/a?b=c"] })).json()) as any;
    const tracked = new URL(reg.trackedLinks["https://example.com/a?b=c"]);
    const res = await call(tracked.pathname + tracked.search, {
      headers: { "CF-Connecting-IP": "198.51.100.7", "User-Agent": RECIPIENT_UA },
      redirect: "manual",
    });
    expect(res.status).toBe(302);
    expect(res.headers.get("Location")).toBe("https://example.com/a?b=c");
    const m = await listOne(ID);
    expect(m.clicks).toHaveLength(1);
    expect(m.status).toBe("clicked");
  });

  it("refuses unsigned or tampered URLs (no open redirect)", async () => {
    await register({ id: ID });
    const res = await call(`/l/${ID}?u=${encodeURIComponent("https://evil.test")}&s=deadbeef`, { redirect: "manual" });
    expect(res.status).toBe(400);
  });
});

describe("PATCH /messages/:id", () => {
  it("updates recipients and subject", async () => {
    await register({ id: ID, source: "mobile-compose" });
    const res = await call(`/messages/${ID}`, {
      method: "PATCH",
      headers: { ...AUTH, ...SENDER },
      body: JSON.stringify({ subject: "Updated", recipients: ["b@example.com"] }),
    });
    expect(res.status).toBe(200);
    const m = await listOne(ID);
    expect(m).toMatchObject({ subject: "Updated", recipients: ["b@example.com"], source: "mobile-compose" });
  });
});

describe("retention", () => {
  it("purges messages and events older than 90 days", async () => {
    const now = Date.now();
    const old = now - 91 * 86_400_000;
    await env.DB.batch([
      env.DB.prepare("INSERT INTO messages (id, sent_at, created_at) VALUES ('oldoldoldoldoldold', ?1, ?1)").bind(old),
      env.DB.prepare(
        "INSERT INTO opens (message_id, opened_at, classification) VALUES ('oldoldoldoldoldold', ?1, 'human')",
      ).bind(old),
      env.DB.prepare("INSERT INTO messages (id, sent_at, created_at) VALUES ('newnewnewnewnewnew', ?1, ?1)").bind(now),
    ]);
    await purgeOld(env, now);
    const ids = (await env.DB.prepare("SELECT id FROM messages").all()).results.map((r: any) => r.id);
    expect(ids).toEqual(["newnewnewnewnewnew"]);
    const opens = await env.DB.prepare("SELECT COUNT(*) AS n FROM opens").first<{ n: number }>();
    expect(opens?.n).toBe(0);
  });
});

describe("classify()", () => {
  const base = { ip: "1.2.3.4", userAgent: RECIPIENT_UA, asn: null, asOrg: null };
  const t0 = 1_000_000;
  it.each([
    [{ asOrg: "Mimecast Ltd" }, "security_scanner:mimecast"],
    [{ asOrg: "Proofpoint, Inc." }, "security_scanner:proofpoint"],
    [{ asOrg: "Microsoft Corporation" }, "security_scanner:microsoft_defender"],
    [{ asOrg: "Apple Inc." }, "apple_mpp"],
    [{ asOrg: "Google LLC" }, "google_network"],
    [{ userAgent: "python-requests/2.31" }, "bot_user_agent"],
  ])("%o -> %s", (over, reason) => {
    expect(classify({ ...base, ...over }, t0 + 60_000, t0, 10_000)).toEqual({ classification: "automated", reason });
  });
  it("treats a normal browser after the window as human", () => {
    expect(classify(base, t0 + 10_000, t0, 10_000).classification).toBe("human");
  });
});

describe("POST /diag", () => {
  it("requires the API key and accepts reports", async () => {
    expect((await call("/diag", { method: "POST", body: "{}" })).status).toBe(401);
    const ok = await call("/diag", { method: "POST", headers: AUTH, body: JSON.stringify({ handler: "x" }) });
    expect(ok.status).toBe(204);
  });
});

describe("signatures", () => {
  const put = (email: string, html: string) =>
    call(`/signatures/${encodeURIComponent(email)}`, { method: "PUT", headers: AUTH, body: JSON.stringify({ html }) });

  it("stores one signature per address (case-insensitive) and returns it on register", async () => {
    expect((await put("Mo@Example.com", "<b>Mo</b><br><a href=\"https://x.test\">x</a>")).status).toBe(200);
    const got = (await (await call("/signatures/mo%40example.com", { headers: AUTH })).json()) as any;
    expect(got.html).toContain("<b>Mo</b>");
    const reg = (await (await register({ id: ID, sender: "mo@example.com" })).json()) as any;
    expect(reg.signature).toContain("<b>Mo</b>");
  });

  it("rejects unsafe HTML, bad addresses and missing auth", async () => {
    expect((await put("mo@example.com", '<img src=x onerror="alert(1)">')).status).toBe(400);
    expect((await put("not-an-email", "<b>x</b>")).status).toBe(400);
    expect((await call("/signatures/mo%40example.com")).status).toBe(401);
  });

  it("PATCH can change the sender", async () => {
    await register({ id: ID, sender: "a@example.com" });
    await call(`/messages/${ID}`, { method: "PATCH", headers: AUTH, body: JSON.stringify({ sender: "b@example.com" }) });
    expect((await listOne(ID)).sender).toBe("b@example.com");
  });
});
