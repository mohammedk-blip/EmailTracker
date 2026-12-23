/**
 * Decides how confident we are that a real person opened an email or clicked a link.
 *
 *   confidence  classification  meaning
 *   high        human           ordinary mail client / browser on an ordinary network
 *   medium      human           fetched through a mailbox provider's image proxy at open time
 *                               (Gmail, Yahoo): almost certainly a real open, but the reader's
 *                               IP, location and device are hidden
 *   low         uncertain       Apple Mail Privacy Protection: Apple downloads images whether
 *                               or not the mail is read, so this can't prove a read
 *   none        automated       security scanners, bots, and anything within seconds of sending
 *
 * None of these signals is perfect; they err on the side of *not* claiming a human open.
 */

export type Classification = "human" | "uncertain" | "automated";
export type Confidence = "high" | "medium" | "low" | "none";

export interface RequestFingerprint {
  ip: string | null;
  userAgent: string;
  asn: number | null;
  asOrg: string | null;
}

export interface ClassifyResult {
  classification: Classification;
  confidence: Confidence;
  reason: string | null;
}

interface Rule {
  reason: string;
  test: (fp: RequestFingerprint) => boolean;
}

const ua = (re: RegExp) => (fp: RequestFingerprint) => re.test(fp.userAgent);
const org = (re: RegExp) => (fp: RequestFingerprint) => !!fp.asOrg && re.test(fp.asOrg);

const isProviderProxy: Rule[] = [
  // Gmail serves images through "GoogleImageProxy" (ggpht.com) when the message is opened.
  { reason: "google_image_proxy", test: ua(/GoogleImageProxy|ggpht\.com/i) },
  { reason: "yahoo_image_proxy", test: ua(/YahooMailProxy/i) },
];

const isApplePrivacy: Rule[] = [
  // Apple MPP prefetches through relays with a bare "Mozilla/5.0" user agent.
  { reason: "apple_mpp", test: (fp) => fp.userAgent.trim() === "Mozilla/5.0" },
  { reason: "apple_mpp", test: org(/\bapple\b/i) },
];

/** Machines: never a person. First match wins. */
const isAutomated: Rule[] = [
  { reason: "security_scanner:mimecast", test: (fp) => /mimecast/i.test(fp.userAgent) || org(/mimecast/i)(fp) },
  { reason: "security_scanner:proofpoint", test: (fp) => /proofpoint/i.test(fp.userAgent) || org(/proofpoint/i)(fp) },
  { reason: "security_scanner:barracuda", test: (fp) => /barracuda/i.test(fp.userAgent) || org(/barracuda/i)(fp) },
  { reason: "security_scanner:cisco", test: org(/cisco|ironport/i) },
  { reason: "security_scanner:trendmicro", test: org(/trend ?micro/i) },
  { reason: "security_scanner:sophos", test: org(/sophos/i) },
  { reason: "security_scanner:forcepoint", test: org(/forcepoint|websense/i) },
  // Microsoft Defender for Office 365 / Safe Links detonate from Microsoft-owned address space.
  { reason: "security_scanner:microsoft_defender", test: org(/microsoft/i) },
  { reason: "security_scanner:microsoft_defender", test: ua(/Microsoft Office Protocol Discovery|BingPreview/i) },
  // Not listed on purpose: "ms-office; MSOffice 16" is how Outlook for Windows itself fetches images,
  // so it is a reader, not a scanner. Defender is caught by its Microsoft network above.
  // Gmail scanning on delivery comes from Google's network with an ordinary browser user agent
  // (seen in testing 5 s after send). The image-proxy user agent is handled separately.
  { reason: "google_network", test: (fp) => org(/\bgoogle\b/i)(fp) && !isProviderProxy.some((r) => r.test(fp)) },
  { reason: "bot_user_agent", test: ua(/bot\b|crawler|spider|preview|headless|python-requests|curl\/|wget\/|go-http-client|okhttp|java\/|libwww|httpclient|axios|node-fetch|scanner/i) },
  { reason: "empty_user_agent", test: (fp) => fp.userAgent.trim() === "" },
];

export function classify(
  fp: RequestFingerprint,
  eventAt: number,
  sentAt: number,
  automatedWindowMs: number,
): ClassifyResult {
  const auto = isAutomated.find((r) => r.test(fp));
  if (auto) return { classification: "automated", confidence: "none", reason: auto.reason };

  // Nobody reads an email within seconds of it being sent: a gateway is scanning or
  // prefetching it on delivery. This also applies to provider proxies.
  if (eventAt - sentAt >= 0 && eventAt - sentAt < automatedWindowMs) {
    return { classification: "automated", confidence: "none", reason: "too_soon_after_send" };
  }

  const proxy = isProviderProxy.find((r) => r.test(fp));
  if (proxy) return { classification: "human", confidence: "medium", reason: proxy.reason };

  const apple = isApplePrivacy.find((r) => r.test(fp));
  if (apple) return { classification: "uncertain", confidence: "low", reason: apple.reason };

  return { classification: "human", confidence: "high", reason: null };
}
