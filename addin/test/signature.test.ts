// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { cleanSignatureHtml, extractSignatureFromBody, removeSignatureBlock } from "../src/shared/signature";

// Shapes taken from real test emails (Outlook on the web signature with an embedded
// logo + link, and a desktop signature with bold name and website link).
const OWA_BODY = `<html><body><div>Hello</div>
<div id="Signature"><table id="pbpsiglinktable"><tbody><tr>
<td><a href="https://outlook.office.com/bookwithme/user/abc@example.com?anonymous&amp;ep=bwmEmailSignature" class="OWAAutoLink"><img src="cid:d12e5263-logo"></a></td>
<td><a href="https://outlook.office.com/bookwithme/user/abc@example.com?anonymous&amp;ep=bwmEmailSignature" style="color: rgb(0,120,212);">Book time to meet with me</a></td>
</tr></tbody></table></div></body></html>`;

const DESKTOP_SIG = `<p class="MsoNormal"><span style="font-family: Calibri; color: rgb(0,32,96);"><b>Mohammed Kamal</b></span><o:p></o:p></p>
<p class="MsoNormal"><span style="font-size: 10pt;">Co-Founder &amp; Partner</span></p>
<!--[if gte mso 9]><xml>junk</xml><![endif]-->
<div><a href="http://www.elgwailykamal.com" onclick="evil()">www.elgwailykamal.com</a></div>
<script>alert(1)</script>`;

describe("extractSignatureFromBody", () => {
  it("finds the Outlook signature block", () => {
    const sig = extractSignatureFromBody(OWA_BODY)!;
    expect(sig).toContain("Book time to meet with me");
    expect(sig).not.toContain("Hello");
  });
  it("returns null when there is no signature", () => {
    expect(extractSignatureFromBody("<html><body><p>Hi</p></body></html>")).toBeNull();
  });
});

describe("cleanSignatureHtml", () => {
  it("keeps links as hyperlinks and drops embedded (cid) images", () => {
    const r = cleanSignatureHtml(extractSignatureFromBody(OWA_BODY)!);
    expect(r.html).toMatch(/<a href="https:\/\/outlook\.office\.com\/bookwithme[^"]*"[^>]*>Book time to meet with me<\/a>/);
    expect(r.html).not.toContain("cid:");
    expect(r.html).not.toContain("class=");
    expect(r.droppedInlineImages).toBe(1);
  });
  it("keeps bold, line structure and styling, removes scripts/handlers/comments", () => {
    const r = cleanSignatureHtml(DESKTOP_SIG);
    expect(r.html).toContain("<b>Mohammed Kamal</b>");
    expect(r.html).toMatch(/<p><span style="font-size: 10pt;">Co-Founder &amp; Partner<\/span><\/p>/);
    expect(r.html).toMatch(/<a href="http:\/\/www\.elgwailykamal\.com" target="_blank">www\.elgwailykamal\.com<\/a>/);
    expect(r.html).not.toMatch(/script|onclick|<!--|o:p|junk/);
  });
  it("blocks javascript: links", () => {
    expect(cleanSignatureHtml('<a href="javascript:alert(1)">x</a>').html).toBe("<a>x</a>");
  });
});

describe("removeSignatureBlock", () => {
  it("removes the signature block and keeps the rest", () => {
    const out = removeSignatureBlock(OWA_BODY);
    expect(out).toContain("Hello");
    expect(out).not.toContain("Book time to meet with me");
  });
  it("leaves a body without a signature unchanged", () => {
    const html = "<html><body><p>Hi</p></body></html>";
    expect(removeSignatureBlock(html)).toBe(html);
  });
});
