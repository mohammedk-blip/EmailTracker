/* global DOMParser, Node, Element */
/**
 * Cleans signature HTML copied from a desktop Outlook signature (pasted, or imported
 * from an email) so it can be stored in roaming settings and set on Outlook mobile.
 * Runs in the task pane only (needs DOMParser). Keeps links, bold/italic, colours,
 * fonts, line breaks and simple tables; drops scripts, event handlers, classes and
 * inline (cid:) images, which don't exist on the phone.
 */

const ALLOWED_TAGS = new Set([
  "a", "b", "strong", "i", "em", "u", "br", "p", "div", "span", "font",
  "img", "table", "tbody", "thead", "tr", "td", "th", "hr", "sup", "sub",
]);
const ALLOWED_ATTRS = new Set([
  "href", "style", "src", "width", "height", "alt", "title", "color", "size", "face",
  "align", "valign", "border", "cellpadding", "cellspacing", "dir", "target",
]);
/** Roaming settings allow ~32 KB in total; keep the signature well under that. */
export const MAX_SIGNATURE_CHARS = 8000;

export interface CleanResult {
  html: string;
  droppedInlineImages: number;
  tooLong: boolean;
}

function safeUrl(u: string, kind: "href" | "src"): boolean {
  const v = u.trim().toLowerCase();
  if (kind === "src") return v.startsWith("https://") || v.startsWith("http://");
  return /^(https?:|mailto:|tel:)/.test(v);
}

export function cleanSignatureHtml(input: string): CleanResult {
  const doc = new DOMParser().parseFromString(`<div id="root">${input}</div>`, "text/html");
  const root = doc.getElementById("root");
  let dropped = 0;
  if (!root) return { html: "", droppedInlineImages: 0, tooLong: false };

  const walk = (el: Element) => {
    for (const child of Array.from(el.children)) {
      const tag = child.tagName.toLowerCase();
      if (["script", "style", "meta", "link", "title", "head", "xml", "o:p"].includes(tag)) {
        child.remove();
        continue;
      }
      if (!ALLOWED_TAGS.has(tag)) {
        // Unwrap unknown elements but keep their content.
        walk(child);
        child.replaceWith(...Array.from(child.childNodes));
        continue;
      }
      for (const attr of Array.from(child.attributes)) {
        const name = attr.name.toLowerCase();
        if (!ALLOWED_ATTRS.has(name)) child.removeAttribute(attr.name);
        else if ((name === "href" || name === "src") && !safeUrl(attr.value, name)) child.removeAttribute(attr.name);
        else if (name === "style" && /expression|javascript:|url\(/i.test(attr.value)) child.removeAttribute(attr.name);
      }
      if (tag === "img" && !child.getAttribute("src")) {
        dropped++; // inline (cid:) or data: images can't be carried to the phone
        child.remove();
        continue;
      }
      if (tag === "a" && child.getAttribute("href")) child.setAttribute("target", "_blank");
      walk(child);
    }
  };
  walk(root);

  // Remove HTML comments (Word/Outlook conditional comments are common in signatures).
  const strip = (n: Node) => {
    for (const c of Array.from(n.childNodes)) {
      if (c.nodeType === Node.COMMENT_NODE) c.remove();
      else strip(c);
    }
  };
  strip(root);

  const html = root.innerHTML
    .replace(/(<br\s*\/?>\s*)+$/i, "")
    .replace(/\s{2,}/g, " ")
    .trim();
  return { html, droppedInlineImages: dropped, tooLong: html.length > MAX_SIGNATURE_CHARS };
}

/**
 * Finds the signature block in an email body produced by Outlook (web, new Outlook,
 * Windows, Mac or mobile all mark it with an element whose id contains "Signature").
 */
export function extractSignatureFromBody(bodyHtml: string): string | null {
  const doc = new DOMParser().parseFromString(bodyHtml, "text/html");
  const candidates = Array.from(doc.querySelectorAll("[id]")).filter((e) =>
    /(^|_|-)signature$|^signature|ms-outlook-mobile-signature/i.test(e.id),
  );
  // Prefer the outermost match (ids like "Signature" wrap inner ones).
  const outer = candidates.find((c) => !candidates.some((o) => o !== c && o.contains(c)));
  const html = outer?.innerHTML.trim();
  return html ? html : null;
}

/**
 * Removes the Outlook signature block from a body (used when copying a draft into new
 * drafts, where Outlook may add the default signature again). Returns the html unchanged
 * if no signature block is found.
 */
export function removeSignatureBlock(bodyHtml: string): string {
  const doc = new DOMParser().parseFromString(bodyHtml, "text/html");
  const candidates = Array.from(doc.querySelectorAll("[id]")).filter((e) =>
    /(^|_|-)signature$|^signature|ms-outlook-mobile-signature/i.test(e.id),
  );
  const outer = candidates.filter((c) => !candidates.some((o) => o !== c && o.contains(c)));
  if (!outer.length) return bodyHtml;
  outer.forEach((e) => e.remove());
  return doc.documentElement.outerHTML;
}
