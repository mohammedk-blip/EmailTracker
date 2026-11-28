/* global document, window, URLSearchParams */
/**
 * The approval page for the Claude connector (connect.html).
 *
 * Claude sends the person here (through the tracker's /authorize) when they add the Email Tracker
 * connector. The person signs in (or is already signed in on the dashboard in this browser), sees
 * exactly what the connector will be able to do, and presses Allow or Cancel. Only then does the
 * tracker hand Claude an access token for that person's account.
 */
import { ApiError, connectorApprove, connectorPending, getMe, type Account, type PendingConnection } from "../shared/api";
import { loadSettings, saveSettings, type TrackerSettings } from "../shared/config";
import { microsoftClientId, signInWithMicrosoft } from "../shared/msSignIn";

const app = document.getElementById("app")!;
const req = new URLSearchParams(window.location.search).get("req") ?? "";

function el<K extends keyof HTMLElementTagNameMap>(tag: K, props: Partial<HTMLElementTagNameMap[K]> & { className?: string } = {}, ...children: (Node | string)[]) {
  const n = document.createElement(tag);
  Object.assign(n, props);
  for (const c of children) n.append(c);
  return n;
}
const show = (...nodes: (Node | string)[]) => app.replaceChildren(...nodes);
const message = (e: unknown) => (e instanceof Error ? e.message : String(e));

function fail(text: string) {
  show(el("p", { className: "error" }, text), el("p", { className: "muted" }, "You can close this window and try adding the connector again from Claude."));
}

function consent(s: TrackerSettings, me: Account, pending: PendingConnection) {
  const err = el("p", { className: "error" });
  const allow = el("button", { className: "primary", textContent: "Allow" });
  const cancel = el("button", { className: "secondary", textContent: "Cancel" });
  const decide = async (approve: boolean) => {
    allow.disabled = cancel.disabled = true;
    err.textContent = "";
    try {
      const r = await connectorApprove(s, req, approve);
      const to = new URL(r.redirectTo);
      const loopback = to.protocol === "http:" && (to.hostname === "localhost" || to.hostname === "127.0.0.1");
      if (to.protocol !== "https:" && !loopback) throw new Error("The tracker returned an unexpected address.");
      window.location.replace(to.toString());
    } catch (e) {
      allow.disabled = cancel.disabled = false;
      err.textContent = e instanceof ApiError && e.status === 404 ? "This request has expired. Start again from Claude." : message(e);
    }
  };
  allow.onclick = () => decide(true);
  cancel.onclick = () => decide(false);
  const local = pending.redirectHost === "an app on this computer";
  show(
    el("p", {}, "An app calling itself ", el("strong", {}, pending.clientName), " wants to connect to your Email Tracker account ", el("strong", {}, me.email ?? me.name), "."),
    el("div", { className: "card" }, "After you choose, you will be sent to:", el("div", { className: "dest" }, local ? "An app on this computer" : pending.redirectHost)),
    el(
      "p",
      { className: "warn" },
      "Only continue if you yourself just started adding this connector in Claude. If someone sent you a link to this page, press Cancel.",
    ),
    el(
      "div",
      { className: "card" },
      "If you allow this, it will be able to:",
      el(
        "ul",
        {},
        el("li", {}, "See your tracked emails: subjects, recipients, opens and clicks"),
        el("li", {}, "See your deals and who needs a follow-up"),
        el("li", {}, "Register emails it sends for you and swap their links for tracked links"),
      ),
    ),
    el("p", { className: "muted" }, "It cannot read your mailbox, send email through the tracker, change your settings or see other people's emails. You can disconnect it at any time in Email Tracker > Settings > Connected apps."),
    el("div", { className: "row" }, allow, cancel),
    err,
  );
}

async function start() {
  if (!/^[A-Za-z0-9_-]{16,128}$/.test(req)) return fail("This link is missing its request. Start again from Claude.");
  let s = loadSettings();
  let pending: PendingConnection;
  try {
    pending = await connectorPending(s, req);
  } catch (e) {
    return fail(e instanceof ApiError && e.status === 404 ? "This request has expired or was already used. Start again from Claude." : message(e));
  }

  let me: Account | null = null;
  if (s.apiKey) me = await getMe(s).catch(() => null);
  if (me) return consent(s, me, pending);

  const clientId = await microsoftClientId(s);
  if (!clientId) return fail("Sign in with Microsoft isn't set up on this tracker, so the connector can't be added yet.");
  const err = el("p", { className: "error" });
  const btn = el("button", { className: "primary", textContent: "Sign in with Microsoft" });
  btn.onclick = async () => {
    btn.disabled = true;
    err.textContent = "";
    try {
      const r = await signInWithMicrosoft({ ...s, apiKey: "" }, clientId, "Dashboard");
      s = r.settings;
      await saveSettings(s);
      consent(s, r.result.user, pending);
    } catch (e) {
      btn.disabled = false;
      err.textContent = message(e);
    }
  };
  show(el("p", {}, "Sign in to choose which Email Tracker account ", el("strong", {}, pending.clientName), " connects to."), el("div", { className: "row" }, btn), err);
}

void start();
