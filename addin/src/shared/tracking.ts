/**
 * Pure HTML helpers shared by the on-send handler, the manual "Track" button
 * and the mobile compose handler. No DOM APIs: the classic Outlook on Windows
 * event runtime is JavaScript-only, so everything here works on strings.
 */

/** Random, unguessable id accepted by the backend (16-64 chars of [A-Za-z0-9_-]). */
export function generateTrackingId(): string {
  const bytes = new Uint8Array(16);
  // The classic Outlook on Windows JS-only runtime may not expose Web Crypto.
  const c: Crypto | undefined = typeof crypto !== "undefined" ? crypto : undefined;
  if (c && typeof c.getRandomValues === "function") c.getRandomValues(bytes);
  else for (let i = 0; i < bytes.length; i++) bytes[i] = Math.floor(Math.random() * 256);
  return Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
}

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/** The pixel address comes from the tracker; only a plain tracker image address is ever put into an email. */
const PIXEL_URL_RE = /^https?:\/\/[A-Za-z0-9.-]+(?::\d{1,5})?\/o\/[A-Za-z0-9_-]{16,64}\.gif$/;

export function pixelTag(pixelUrl: string): string {
  if (!PIXEL_URL_RE.test(pixelUrl)) throw new Error("The tracker returned an unexpected tracking address.");
  // Explicit size + display:block + empty alt keeps it invisible in every client
  // and avoids a "broken image" icon when images are blocked.
  return (
    `<img src="${pixelUrl}" width="1" height="1" alt="" ` +
    `style="display:block;width:1px;height:1px;border:0;margin:0;padding:0;" ` +
    `data-tracker="1">`
  );
}

const asList = (o: string | string[]) => (Array.isArray(o) ? o : [o]).map((x) => x.replace(/\/+$/, "")).filter(Boolean);

function pixelRegExp(origins: string | string[]): RegExp {
  const alt = asList(origins).map(escapeRegExp).join("|");
  return new RegExp(`<img\\b[^>]*\\bsrc\\s*=\\s*["']?(?:${alt})/o/([A-Za-z0-9_-]+)\\.gif[^>]*>`, "gi");
}

/**
 * Removes every tracking pixel of ours that is already in the body.
 * Replies and forwards quote earlier tracked mail; without this, the new
 * recipient opening the reply would be recorded as an open of the old message.
 */
export function stripTrackingPixels(html: string, origins: string | string[]): string {
  return html.replace(pixelRegExp(origins), "");
}

/** Tracking ids of our pixels found in the body, in document order, without duplicates. */
export function extractTrackingIds(html: string, origins: string | string[]): string[] {
  const out: string[] = [];
  const re = pixelRegExp(origins);
  let m: RegExpExecArray | null;
  while ((m = re.exec(html)) !== null) if (out.indexOf(m[1]) === -1) out.push(m[1]);
  return out;
}

/** Appends the pixel just before </body> (or at the end if there is no body tag). */
export function appendPixel(html: string, pixelUrl: string): string {
  const tag = pixelTag(pixelUrl);
  const idx = html.search(/<\/body\s*>/i);
  return idx === -1 ? html + tag : html.slice(0, idx) + tag + html.slice(idx);
}

function decodeEntities(s: string): string {
  return s
    .replace(/&amp;/gi, "&")
    .replace(/&#38;/g, "&")
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/g, "'");
}

function encodeAttr(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/'/g, "&#39;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

const HREF_RE = /(<a\b[^>]*?\bhref\s*=\s*)(["'])(.*?)\2/gi;

/** Returns the distinct http(s) link targets in the body, excluding links already tracked. */
export function extractLinks(html: string, origins: string | string[]): string[] {
  const own = asList(origins);
  const out: string[] = [];
  const re = new RegExp(HREF_RE.source, "gi");
  let m: RegExpExecArray | null;
  while ((m = re.exec(html)) !== null) {
    const url = decodeEntities(m[3].trim());
    if (!/^https?:\/\//i.test(url)) continue;
    if (own.some((o) => url.indexOf(o + "/") === 0)) continue;
    if (out.indexOf(url) === -1) out.push(url);
  }
  return out;
}

/** Replaces each original href with its tracked equivalent (map from extractLinks -> backend). */
export function rewriteLinks(html: string, tracked: Record<string, string>): string {
  return html.replace(HREF_RE, (whole, prefix: string, quote: string, raw: string) => {
    const key = decodeEntities(raw.trim());
    // Own properties only: a quoted link like href="toString" must not pick up Object.prototype members.
    const t = Object.prototype.hasOwnProperty.call(tracked, key) ? tracked[key] : undefined;
    return typeof t === "string" ? `${prefix}${quote}${encodeAttr(t)}${quote}` : whole;
  });
}

/**
 * The mobile signature setting accepts HTML, but people usually type plain lines.
 * If it contains no HTML tags, escape it and turn line breaks into <br>.
 */
export function signatureToHtml(sig: string): string {
  if (!sig.trim()) return "";
  if (/<[a-z][^>]*>/i.test(sig)) return sig;
  const esc = sig.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  return esc.trim().split(/\r?\n/).join("<br>");
}
