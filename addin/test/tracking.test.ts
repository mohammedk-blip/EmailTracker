import { describe, expect, it } from "vitest";
import {
  appendPixel,
  extractLinks,
  extractTrackingIds,
  generateTrackingId,
  rewriteLinks,
  signatureToHtml,
  stripTrackingPixels,
} from "../src/shared/tracking";

const API = "https://tracker.example.workers.dev";

describe("generateTrackingId", () => {
  it("matches the backend's id format", () => {
    expect(generateTrackingId()).toMatch(/^[A-Za-z0-9_-]{16,64}$/);
    expect(generateTrackingId()).not.toBe(generateTrackingId());
  });
});

describe("appendPixel / stripTrackingPixels", () => {
  it("inserts before </body>", () => {
    const out = appendPixel("<html><body><p>Hi</p></body></html>", `${API}/o/abcdefghij0123456789.gif`);
    expect(out).toMatch(/<p>Hi<\/p><img src="https:\/\/tracker\.example\.workers\.dev\/o\/abcdefghij0123456789\.gif"[^>]*><\/body>/);
  });

  it("appends at the end when there is no body tag", () => {
    expect(appendPixel("<p>Hi</p>", `${API}/o/abcdefghij0123456789.gif`)).toMatch(/^<p>Hi<\/p><img /);
  });

  it("removes pixels quoted from earlier tracked mail, but nothing else", () => {
    const html =
      `<p>Reply</p><div>quoted<img src="${API}/o/oldoldoldoldold1.gif" width="1" height="1" alt=""></div>` +
      `<img src="https://cdn.example.com/logo.png">`;
    const out = stripTrackingPixels(html, API);
    expect(out).not.toContain("/o/oldoldoldoldold1.gif");
    expect(out).toContain("logo.png");
  });

  it("is idempotent when re-applied with the same id", () => {
    const pixel = `${API}/o/same0000same0000.gif`;
    const once = appendPixel("<body>x</body>", pixel);
    const twice = appendPixel(stripTrackingPixels(once, API), pixel);
    expect(twice).toBe(once);
  });
});

describe("extractLinks / rewriteLinks", () => {
  const html =
    `<a href="https://example.com/a?x=1&amp;y=2">A</a> ` +
    `<a class="c" href='http://example.org/b'>B</a> ` +
    `<a href="mailto:x@y.z">mail</a> ` +
    `<a href="${API}/l/abc?u=x&amp;s=y">already tracked</a> ` +
    `<a href="https://example.com/a?x=1&amp;y=2">A again</a>`;

  it("finds distinct http(s) links, decodes &amp;, skips mailto and tracked links", () => {
    expect(extractLinks(html, API)).toEqual(["https://example.com/a?x=1&y=2", "http://example.org/b"]);
  });

  it("rewrites every occurrence and HTML-encodes the new href", () => {
    const out = rewriteLinks(html, {
      "https://example.com/a?x=1&y=2": `${API}/l/id?u=enc&s=1`,
      "http://example.org/b": `${API}/l/id?u=enc2&s=2`,
    });
    expect(out.match(/\/l\/id\?u=enc&amp;s=1/g)).toHaveLength(2);
    expect(out).toContain(`class="c" href='${API}/l/id?u=enc2&amp;s=2'`);
    expect(out).toContain('href="mailto:x@y.z"');
  });
});

describe("signatureToHtml", () => {
  it("turns plain lines into <br> and escapes HTML characters", () => {
    expect(signatureToHtml("Mohammed Kamal\nManaging Partner, A & B\nTel: +1")).toBe(
      "Mohammed Kamal<br>Managing Partner, A &amp; B<br>Tel: +1",
    );
  });
  it("leaves real HTML alone and handles empty input", () => {
    expect(signatureToHtml("<b>Mo</b><br>X")).toBe("<b>Mo</b><br>X");
    expect(signatureToHtml("   ")).toBe("");
  });
});

describe("extractTrackingIds / multiple tracking origins", () => {
  const CUSTOM = "https://t.example.com";
  const html =
    `<p>Hi</p><img src="${API}/o/aaaaaaaaaaaaaaaa1.gif" width="1">` +
    `<div>quoted <img alt="" src='${CUSTOM}/o/bbbbbbbbbbbbbbbb2.gif'></div>` +
    `<img src="${API}/o/aaaaaaaaaaaaaaaa1.gif"><img src="https://other.example/o/cccccccccccccccc3.gif">`;

  it("finds our ids across origins, in order, without duplicates", () => {
    expect(extractTrackingIds(html, [API, CUSTOM])).toEqual(["aaaaaaaaaaaaaaaa1", "bbbbbbbbbbbbbbbb2"]);
    expect(extractTrackingIds(html, API)).toEqual(["aaaaaaaaaaaaaaaa1"]);
  });

  it("strips pixels and skips tracked links for every own origin", () => {
    const out = stripTrackingPixels(html, [API, CUSTOM]);
    expect(out).not.toContain("/o/aaaa");
    expect(out).not.toContain("/o/bbbb");
    expect(out).toContain("other.example/o/cccc");
    const links = `<a href="${CUSTOM}/l/x?u=1">t</a><a href="https://real.example/page">r</a>`;
    expect(extractLinks(links, [API, CUSTOM])).toEqual(["https://real.example/page"]);
  });
});
