// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from "vitest";
import { listPending, markPendingOpened, PENDING_MAX_AGE_MS, removePending, savePending, type PendingBatch } from "../src/shared/pendingCopies";

const NOW = 1_800_000_000_000;
const batch = (id: string, over: Partial<PendingBatch> = {}): PendingBatch => ({
  id,
  mailbox: "Mo@Example.com",
  subject: "Teaser",
  createdAt: NOW,
  skipped: [],
  items: [
    { recipient: "a@buyer.com", id: "ida", htmlBody: "<p>Hi</p><img src=\"https://t.example/o/ida.gif\">" },
    { recipient: "b@buyer.com", id: "idb", htmlBody: "<p>Hi</p><img src=\"https://t.example/o/idb.gif\">" },
  ],
  ...over,
});

// An in-memory localStorage: newer Node versions ship their own half-working global of that
// name, which hides jsdom's, so the tests bring one that behaves the same everywhere.
let store: Map<string, string>;
let refuseWrites = false;
beforeEach(() => {
  store = new Map();
  refuseWrites = false;
  Object.defineProperty(window, "localStorage", {
    configurable: true,
    value: {
      getItem: (k: string) => (store.has(k) ? store.get(k)! : null),
      setItem: (k: string, v: string) => {
        if (refuseWrites) throw new Error("QuotaExceededError");
        store.set(k, String(v));
      },
      removeItem: (k: string) => void store.delete(k),
    },
  });
});

describe("pending individual copies", () => {
  it("keeps prepared copies for the mailbox they were prepared in", () => {
    savePending(batch("g1"), NOW);
    expect(listPending("mo@example.com", NOW).map((b) => b.id)).toEqual(["g1"]); // address case doesn't matter
    expect(listPending("other@example.com", NOW)).toEqual([]);
    expect(listPending("mo@example.com", NOW)[0].items[1].htmlBody).toContain("/o/idb.gif");
  });

  it("remembers which copies were opened, and removes a finished set", () => {
    savePending(batch("g1"), NOW);
    savePending(batch("g2", { createdAt: NOW + 5 }), NOW);
    markPendingOpened("g1", "b@buyer.com", NOW);
    const [g1, g2] = listPending("mo@example.com", NOW);
    expect(g1.items.map((i) => !!i.opened)).toEqual([false, true]);
    expect(g2.items.some((i) => i.opened)).toBe(false);
    removePending("g1", NOW);
    expect(listPending("mo@example.com", NOW).map((b) => b.id)).toEqual(["g2"]);
    removePending("g2", NOW);
    expect(window.localStorage.getItem("trackerPendingCopies")).toBeNull();
  });

  it("replaces a set saved again with the same id", () => {
    savePending(batch("g1"), NOW);
    savePending(batch("g1", { subject: "Teaser v2" }), NOW);
    expect(listPending("mo@example.com", NOW).map((b) => b.subject)).toEqual(["Teaser v2"]);
  });

  it("forgets copies after a week", () => {
    savePending(batch("old", { createdAt: NOW - PENDING_MAX_AGE_MS - 1 }), NOW - PENDING_MAX_AGE_MS - 1);
    savePending(batch("new"), NOW);
    expect(listPending("mo@example.com", NOW).map((b) => b.id)).toEqual(["new"]);
  });

  it("survives damaged storage", () => {
    window.localStorage.setItem("trackerPendingCopies", "{not json");
    expect(listPending("mo@example.com", NOW)).toEqual([]);
    window.localStorage.setItem("trackerPendingCopies", JSON.stringify([{ id: 5 }, null, batch("ok")]));
    expect(listPending("mo@example.com", NOW).map((b) => b.id)).toEqual(["ok"]);
  });

  it("says so when the browser refuses to store the copies", () => {
    refuseWrites = true;
    expect(() => savePending(batch("g1"), NOW)).toThrow(/wouldn't save the prepared copies/);
  });
});
