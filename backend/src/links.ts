/** Finding and rewriting links in an HTML email body (server-side twin of the add-in's tracking.ts). */

/** Single pass, so "&amp;quot;" becomes the text "&quot;" as a browser would read it, not a quote. */
function decodeEntities(s: string): string {
  const map: Record<string, string> = { "&amp;": "&", "&#38;": "&", "&quot;": '"', "&#39;": "'" };
  return s.replace(/&amp;|&#38;|&quot;|&#39;/gi, (m) => map[m.toLowerCase()]);
}
const encodeAttr = (s: string): string =>
  s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/'/g, "&#39;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
// Bounded on purpose: with open-ended quantifiers a body of unclosed "<a " tags takes quadratic time.
const HREF_SRC = "(<a\\b[^<>]{0,2000}?\\bhref\\s{0,20}=\\s{0,20})([\"'])([^\"'<>\\n]{0,4000})\\2";

/** Distinct http(s) link targets in the body, leaving out links that are already tracked. */
export function extractLinks(html: string, ownOrigins: string[]): string[] {
  const out: string[] = [];
  const re = new RegExp(HREF_SRC, "gi");
  let m: RegExpExecArray | null;
  while ((m = re.exec(html)) !== null) {
    const url = decodeEntities(m[3].trim());
    if (!/^https?:\/\//i.test(url)) continue;
    if (ownOrigins.some((o) => url.startsWith(o.replace(/\/+$/, "") + "/"))) continue;
    if (!out.includes(url)) out.push(url);
  }
  return out;
}

/** Replaces each original href with its tracked equivalent. */
export function rewriteLinks(html: string, tracked: Record<string, string>): string {
  return html.replace(new RegExp(HREF_SRC, "gi"), (whole, prefix: string, quote: string, raw: string) => {
    const key = decodeEntities(raw.trim());
    // Own properties only: a link like href="constructor" must not pick up Object.prototype members.
    const t = Object.prototype.hasOwnProperty.call(tracked, key) ? tracked[key] : undefined;
    return typeof t === "string" ? `${prefix}${quote}${encodeAttr(t)}${quote}` : whole;
  });
}
