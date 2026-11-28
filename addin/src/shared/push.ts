/* global navigator, window, Notification, location, atob */
/**
 * Browser push notifications for the dashboard (not available inside Outlook's add-in pane).
 * On iPhone/iPad, push only works after the dashboard is added to the Home Screen.
 */
import { getPushKey, pushSubscribe, pushUnsubscribe } from "./api";
import type { TrackerSettings } from "./config";
import { mark } from "./mailbox";

export type PushSupport = "ok" | "needs-install" | "unsupported";

export function pushSupport(): PushSupport {
  const hasApis = typeof navigator !== "undefined" && "serviceWorker" in navigator && typeof window !== "undefined" && "PushManager" in window && "Notification" in window;
  if (hasApis) return "ok";
  const ios = typeof navigator !== "undefined" && /iPhone|iPad|iPod/.test(navigator.userAgent);
  const standalone = typeof navigator !== "undefined" && (navigator as unknown as { standalone?: boolean }).standalone === true;
  return ios && !standalone ? "needs-install" : "unsupported";
}

function keyBytes(b64url: string): Uint8Array {
  const p = b64url.replace(/-/g, "+").replace(/_/g, "/");
  const bin = atob(p + "=".repeat((4 - (p.length % 4)) % 4));
  return Uint8Array.from(bin, (c) => c.charCodeAt(0));
}

function deviceLabel(): string {
  const ua = navigator.userAgent;
  const device = /iPhone/.test(ua) ? "iPhone" : /iPad/.test(ua) ? "iPad" : /Android/.test(ua) ? "Android" : /Mac/.test(ua) ? "Mac" : /Windows/.test(ua) ? "Windows" : "Device";
  const browser = /Edg\//.test(ua) ? "Edge" : /Chrome\//.test(ua) ? "Chrome" : /Firefox\//.test(ua) ? "Firefox" : /Safari\//.test(ua) ? "Safari" : "browser";
  return `${device} · ${browser}`;
}

async function registration(): Promise<ServiceWorkerRegistration> {
  await navigator.serviceWorker.register("sw.js");
  return navigator.serviceWorker.ready;
}

export async function currentPushEndpoint(): Promise<string | null> {
  if (pushSupport() !== "ok") return null;
  try {
    const reg = await navigator.serviceWorker.getRegistration();
    const sub = await reg?.pushManager.getSubscription();
    return sub?.endpoint ?? null;
  } catch {
    return null;
  }
}

export async function enablePush(s: TrackerSettings): Promise<void> {
  if (pushSupport() !== "ok") throw new Error("This browser doesn't support push notifications.");
  mark(`push: permission before asking = ${Notification.permission}`);
  const permission = await Notification.requestPermission();
  mark(`push: permission after asking = ${permission}`);
  if (permission !== "granted") throw new Error("Notifications were not allowed. Enable them for this site in your browser or phone settings.");
  const reg = await registration();
  mark("push: service worker ready");
  const { publicKey } = await getPushKey(s);
  const existing = await reg.pushManager.getSubscription();
  mark(existing ? "push: reusing this browser's subscription" : "push: subscribing");
  const sub = existing ?? (await reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: keyBytes(publicKey) as BufferSource }));
  mark("push: subscribed");
  const json = sub.toJSON();
  await pushSubscribe(s, { endpoint: json.endpoint, keys: json.keys, origin: location.origin, label: deviceLabel() });
}

export async function disablePush(s: TrackerSettings): Promise<void> {
  const reg = await navigator.serviceWorker.getRegistration();
  const sub = await reg?.pushManager.getSubscription();
  if (!sub) return;
  await pushUnsubscribe(s, sub.endpoint).catch(() => undefined);
  await sub.unsubscribe();
}
