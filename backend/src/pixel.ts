/**
 * The 1x1 tracking image, for emails Claude sends through a mail connector.
 * Mirrors addin/src/shared/tracking.ts so both put exactly the same tag in an email
 * (the add-in recognises and strips its own images in replies by this shape).
 */

/** Only a plain tracker image address is ever put into an email. */
const PIXEL_URL_RE = /^https?:\/\/[A-Za-z0-9.-]+(?::\d{1,5})?\/o\/[A-Za-z0-9_-]{16,64}\.gif$/;

export function pixelTag(pixelUrl: string): string {
  if (!PIXEL_URL_RE.test(pixelUrl)) throw new Error("unexpected tracking image address");
  // Explicit size + display:block + empty alt keeps it invisible and avoids a broken-image icon.
  return (
    `<img src="${pixelUrl}" width="1" height="1" alt="" ` +
    `style="display:block;width:1px;height:1px;border:0;margin:0;padding:0;" ` +
    `data-tracker="1">`
  );
}

const escapeRegExp = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

function pixelRegExp(origins: string[]): RegExp {
  const alt = origins.map((o) => escapeRegExp(o.replace(/\/+$/, ""))).filter(Boolean).join("|");
  return new RegExp(`<img\\b[^>]*\\bsrc\\s*=\\s*["']?(?:${alt})/o/([A-Za-z0-9_-]+)\\.gif[^>]*>`, "gi");
}

/** Removes our tracking images already in the body (quoted from earlier tracked mail in replies and forwards). */
export function stripTrackingPixels(html: string, origins: string[]): string {
  return origins.length ? html.replace(pixelRegExp(origins), "") : html;
}

/** Appends the image just before </body> (or at the end if there is no body tag). */
export function appendPixel(html: string, pixelUrl: string): string {
  const tag = pixelTag(pixelUrl);
  const idx = html.search(/<\/body\s*>/i);
  return idx === -1 ? html + tag : html.slice(0, idx) + tag + html.slice(idx);
}
