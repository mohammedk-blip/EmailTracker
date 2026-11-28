/** Finding and rewriting links in an HTML email body (server-side twin of the add-in's tracking.ts). */

function decodeEntities(s: string): string {
  return s.replace(/&amp;/gi, "&").replace(/&#38;/g, "&").replace(/&quot;/gi, '"').replace(/&#39;/g, "'");
}
const encodeAttr = (s: string): string => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;");
const HREF_SRC = "(<a\\b[^>]*?\\bhref\\s*=\\s*)([\"'])(.*?)\\2";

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
    const t = tracked[decodeEntities(raw.trim())];
    return t ? `${prefix}${quote}${encodeAttr(t)}${quote}` : whole;
  });
}
