/**
 * Heuristics that separate real human opens/clicks from machine traffic.
 *
 * None of these signals is perfect. They are written to err on the side of
 * labelling something "automated" when a well-known proxy or scanner is
 * involved, because a false "human open" is the more misleading mistake.
 */

export type Classification = "human" | "automated";

export interface RequestFingerprint {
  ip: string | null;
  userAgent: string;
  asn: number | null;
  asOrg: string | null;
}

export interface ClassifyResult {
  classification: Classification;
  reason: string | null;
}

interface Rule {
  reason: string;
  test: (fp: RequestFingerprint) => boolean;
}

const ua = (re: RegExp) => (fp: RequestFingerprint) => re.test(fp.userAgent);
const org = (re: RegExp) => (fp: RequestFingerprint) => !!fp.asOrg && re.test(fp.asOrg);

/**
 * Ordered rules: the first match wins and its `reason` is stored.
 *
 * Apple Mail Privacy Protection (MPP): Apple prefetches remote images through
 * its own relays, with a bare "Mozilla/5.0" user agent, and the egress IPs
 * belong to Apple or to CDN partners. MPP fetches happen whether or not the
 * recipient reads the mail.
 *
 * Google: Gmail serves all images through "GoogleImageProxy" (ggpht.com).
 * Gmail fetches when the message is rendered, so it often *is* a real open,
 * but the IP/location are Google's and Gmail may also prefetch. We label it
 * automated to stay conservative.
 */
const RULES: Rule[] = [
  { reason: "apple_mpp", test: (fp) => fp.userAgent.trim() === "Mozilla/5.0" },
  { reason: "apple_mpp", test: org(/\bapple\b/i) },
  { reason: "google_image_proxy", test: ua(/GoogleImageProxy|ggpht\.com/i) },
  // Gmail also scans/prefetches on delivery from Google's network with an ordinary
  // Chrome user agent (seen in testing: an "open" 5 s after send from Google LLC).
  { reason: "google_network", test: org(/\bgoogle\b/i) },
  { reason: "yahoo_image_proxy", test: ua(/YahooMailProxy/i) },
  { reason: "security_scanner:mimecast", test: (fp) => /mimecast/i.test(fp.userAgent) || org(/mimecast/i)(fp) },
  { reason: "security_scanner:proofpoint", test: (fp) => /proofpoint/i.test(fp.userAgent) || org(/proofpoint/i)(fp) },
  { reason: "security_scanner:barracuda", test: (fp) => /barracuda/i.test(fp.userAgent) || org(/barracuda/i)(fp) },
  { reason: "security_scanner:cisco", test: org(/cisco|ironport/i) },
  { reason: "security_scanner:trendmicro", test: org(/trend ?micro/i) },
  { reason: "security_scanner:sophos", test: org(/sophos/i) },
  { reason: "security_scanner:forcepoint", test: org(/forcepoint|websense/i) },
  // Microsoft Defender for Office 365 / Safe Links / Safe Attachments
  // detonate links and images from Microsoft-owned address space.
  { reason: "security_scanner:microsoft_defender", test: org(/microsoft/i) },
  { reason: "security_scanner:microsoft_defender", test: ua(/Microsoft Office Protocol Discovery|ms-office; MSOffice 16|BingPreview/i) },
  // Generic bots, link-preview fetchers and HTTP libraries.
  { reason: "bot_user_agent", test: ua(/bot\b|crawler|spider|preview|headless|python-requests|curl\/|wget\/|go-http-client|okhttp|java\/|libwww|httpclient|axios|node-fetch|scanner/i) },
  { reason: "empty_user_agent", test: (fp) => fp.userAgent.trim() === "" },
];

export function classify(
  fp: RequestFingerprint,
  eventAt: number,
  sentAt: number,
  automatedWindowMs: number,
): ClassifyResult {
  for (const rule of RULES) {
    if (rule.test(fp)) return { classification: "automated", reason: rule.reason };
  }
  // Nobody reads an email within seconds of it being sent: this is almost
  // always a gateway scanning or prefetching the message on delivery.
  if (eventAt - sentAt >= 0 && eventAt - sentAt < automatedWindowMs) {
    return { classification: "automated", reason: "too_soon_after_send" };
  }
  return { classification: "human", reason: null };
}
