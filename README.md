# Outlook Email Tracker

Open and click tracking for emails sent from Outlook. It has two parts:

| Folder | What it is |
|---|---|
| [`backend/`](backend) | Cloudflare Worker + D1 (TypeScript). Registers sent emails, serves the tracking pixel, logs opens and clicks, labels each one *human* or *likely automated*, and deletes data after 90 days. |
| [`addin/`](addin) | Outlook add-in (Office.js, TypeScript, React, scaffolded from the `yo office` React template). Adds the pixel when you click **Send**, has a per-email on/off switch, a manual **Track this email** button, and a task pane listing tracked emails. |

```
Outlook (compose) ──POST /messages──▶ Worker ──▶ D1
      │  appends <img src=/o/{id}.gif> (+ optional /l/{id}?u=… links)
      ▼
Recipient's mail client ──GET /o/{id}.gif──▶ Worker: classify → log open
Recipient clicks link   ──GET /l/{id}?u=&s=─▶ Worker: log click → 302 to original URL
Task pane ──GET /messages──▶ Worker: emails + opens + clicks + summary
```

### Current deployment

| Part | URL | Redeploy |
|---|---|---|
| Backend Worker + D1 (`outlook-tracker`) | https://outlook-tracker.mohammedk.workers.dev | `cd backend && npx wrangler deploy` |
| Add-in static files (`outlook-tracker-addin`, Workers static assets) | https://outlook-tracker-addin.mohammedk.workers.dev | `cd addin && npm run deploy` (builds with the URLs above, then `wrangler deploy`) |
| Manifest to sideload or upload | https://outlook-tracker-addin.mohammedk.workers.dev/manifest.xml | — |
| **Dashboard** (tracked emails without opening Outlook; bookmark or add to phone home screen) | https://outlook-tracker-addin.mohammedk.workers.dev/dashboard.html | deployed with the add-in |

The add-in is hosted with **Workers static assets** (`addin/wrangler.jsonc`), Cloudflare's successor to Pages, rather than a classic Pages project. `npm run deploy` sets environment variables inline, so on Windows run it from Git Bash or WSL.

---

## 1. What Outlook supports, by client

Checked against Microsoft's Office Add-ins docs (source pages in `OfficeDev/office-js-docs-pr`, dated Aug 2025 – Nov 2026). The main pages are *Activate add-ins with events*, *Smart Alerts (OnMessageSend)*, *Event-based activation in Outlook mobile add-ins*, *Outlook JavaScript APIs supported on mobile*, and *Add mobile support*.

| Capability | Web / new Outlook on Windows | Classic Outlook on Windows | Outlook on Mac (new UI) | iOS / Android |
|---|---|---|---|---|
| `OnMessageSend` (Smart Alerts, Mailbox 1.12) | ✅ | ✅ Version 2206+ | ✅ 16.65+ | ❌ not available |
| `OnNewMessageCompose` (1.10) | ✅ | ✅ | ✅ | ✅ 4.2352+ |
| `OnMessageRecipientsChanged` (1.11) | ✅ | ✅ | ✅ | ✅ 4.2425+ |
| `body.setAsync` / `getAsync` in compose | ✅ | ✅ | ✅ | ❌ listed as unsupported on mobile |
| `body.setSignatureAsync` (1.10) | ✅ | ✅ | ✅ | ✅ 4.2352+ |
| `sessionData` (1.11) | ✅ | ✅ | ✅ | ✅ 4.2425+ |
| Compose-mode buttons and task panes | ✅ | ✅ | ✅ | ❌ mobile add-ins only get read-mode buttons |
| Unified JSON manifest | ✅ | ✅ | ❌ | ❌ (so this project uses the **XML manifest**) |

What this means in practice:

* **Desktop and web: tracking happens automatically on Send.** The `OnMessageSend` handler registers the email, removes pixels quoted from earlier tracked emails, optionally rewrites links, appends the pixel, and lets the send go through. It always calls `event.completed({ allowEvent: true })`, so a tracking failure never blocks sending. `SendMode="PromptUser"` means that if the add-in can't load or times out, the user can still click **Send Anyway**.
* **Mobile is best effort, and works differently.** Outlook mobile has no on-send event, can't edit the body, and shows no buttons while composing. The manual button therefore **can't** be the mobile fallback. Instead, when you start a new message on mobile, `OnNewMessageCompose` registers it and inserts the pixel **as the email signature**. `OnMessageRecipientsChanged` then fills in the recipients and subject. Trade-offs:
  * Outlook mobile replaces your signature with the add-in's. Paste your own signature into **Settings → Mobile signature (HTML)** so it is kept.
  * The send time isn't known on mobile. The best estimate is the moment recipients last changed, so the "opened within 10 seconds of sending" rule is weaker for mobile emails.
  * Every new message, reply or forward gets tracked while **Track emails written in Outlook mobile** is on. There is no per-email switch on mobile.
  * Pixels quoted from earlier emails can't be removed on mobile, because that would require editing the body.
* **The manual "Track this email" button** works on web, Windows and Mac. Use it where on-send isn't running. Examples: a classic Outlook older than Version 2206, or an Outlook that ignores sideloaded event-based add-ins.
* **Deployment caveat (Microsoft):** in production, event-based add-ins only launch automatically when an **admin deploys them** through the Microsoft 365 admin center (Integrated apps). Sideloading works for testing.
* Microsoft's docs also note that event handlers time out after about 300 seconds, and that cross-origin calls from the handler are supported. That is why the backend sends CORS headers. The add-in gives up on the backend after 8 seconds and sends the email untracked.

---

## 2. Backend (Cloudflare Worker + D1)

### API

All `/…` API routes below need `Authorization: Bearer <key>`. The `API_KEY` secret is the built-in **owner** (admin) account; other people get their own keys (see *Accounts*). Every account sees only its own data.

| Method | Path | Purpose |
|---|---|---|
| `POST` | `/messages` | Register a sent email: `{ id?, subject, recipients[], sender?, sentAt?, source?, links?[], tag?, candidateIds?[] }`. Returns `{ tracked, id, pixelUrl, trackedLinks, signature, origins }`. Same `id` again updates it. If a recipient is on the never-track list, or every recipient is a colleague (see "Colleagues are not tracked"), it returns `{ tracked: false, reason }` and stores nothing. |
| `POST` | `/messages/batch` | "Send individually": pre-registers one hidden draft per recipient (max 50) and returns a pixel and tracked links for each. |
| `GET` | `/messages?limit=&offset=&sender=&tag=&ids=` | Emails with opens, clicks, `status` and `confidence`. |
| `GET` `PATCH` `DELETE` | `/messages/:id` | One email; update `subject`, `recipients`, `sender`, `tag`, `sentAt`; delete it with its events. |
| `GET` | `/deals`, `/deals/:tag` | Deal (tag) summaries; one deal with per-recipient engagement ranking. |
| `GET` | `/digest?hours=24` | Opened, clicked and needs-follow-up lists (same content as the daily digest). |
| `GET` `PATCH` | `/me` | Your account and settings (never-track list, alerts, webhook, digest time). |
| `GET` `POST` | `/users`, `DELETE /users/:id`, `POST /users/:id/rotate-key` | Admin only: manage team accounts. A new key is shown once; only its hash is stored. |
| `GET` `PUT` `DELETE` | `/signatures/:email` | Mobile signature per sending address. |
| `GET` | `/push/key`, `/push/subscriptions`; `POST`/`DELETE /push/subscribe`; `POST /push/test` | Browser push notifications. |
| `GET` | `/o/:id.gif` (public) | 1×1 transparent GIF with no-cache headers; logs the open in the background. |
| `GET` | `/l/:id?u=<url>&s=<sig>` (public) | Logs the click, then `302` redirects. `s` is an HMAC of `id + url`, so the endpoint can't be used as an open redirect. |
| `GET` | `/health` (public) | Liveness check. |

**Confidence.** Every open and click gets a confidence that a real person was behind it:

| Confidence | Shown as | When |
|---|---|---|
| **high** | Human · high confidence | Ordinary mail client or browser on an ordinary network, more than 10 seconds after sending |
| **medium** | Human · medium confidence | Fetched through Gmail's or Yahoo's image proxy after the send window. Gmail fetches when the email is opened, so this is almost certainly a real open, but the reader's location and device are hidden. |
| **low** | Uncertain · low confidence | Apple Mail Privacy Protection. Apple downloads images whether or not the email is read, so it can't prove a read. Gives the status *Possibly opened*. |
| **none** | Automated | Security scanners (Mimecast, Proofpoint, Barracuda, Cisco, Trend Micro, Sophos, Forcepoint, Microsoft-owned networks = Defender / Safe Links), Google's network without the image-proxy user agent (Gmail scanning on delivery), bots and HTTP tools, and anything within `AUTOMATED_WINDOW_SECONDS` (10) of sending |

Email status is the best evidence seen: `clicked` → `opened` (high or medium) → `possibly_opened` (low only) → `automated_only` → `not_opened`.

**Opens from the sender are dropped.** Every authenticated API call records the caller's IP, user agent and network (ASN) *for that account*. A pixel hit is treated as the sender's own, and only counted in `ignoredSenderOpens`, when it comes from the same IP (or the same IPv6 /64, i.e. the same home or office network), or has the same user agent **and** the same network as a known device (`SENDER_MATCH=ip_or_ua_network`, the default). A user agent alone is not used: everyone on the same Outlook or browser version has an identical one, so matching on it would hide real recipients. Other modes: `ip_or_ua` (user agent alone is enough), `ip`, `off`.

**Retention.** A daily cron (`17 3 * * *`) deletes emails, opens and clicks older than `RETENTION_DAYS` (90), unsent individual copies and empty mobile drafts older than 7 days, and stale sender fingerprints. An hourly cron (`5 * * * *`) sends daily digests.

### Deploy

Requires Node 20+ and a Cloudflare account.

```bash
cd backend
npm ci
npx wrangler login

# 1. Create the database and paste the printed database_id into wrangler.jsonc
npx wrangler d1 create outlook-tracker

# 2. Create the tables
npm run db:migrate:remote

# 3. Secrets (use long random values, e.g. `openssl rand -hex 32`)
npx wrangler secret put API_KEY
npx wrangler secret put LINK_SIGNING_SECRET

# 4. In wrangler.jsonc, set ALLOWED_ORIGINS to wherever the add-in is hosted
#    (e.g. https://outlook-tracker-addin.pages.dev), then:
npm run deploy        # prints https://outlook-tracker.<subdomain>.workers.dev
```

To use your own domain, add a route or custom domain in `wrangler.jsonc`. A neutral domain looks less suspicious to spam filters than `*.workers.dev`.

### Local development and tests

```bash
cd backend
cp .dev.vars.example .dev.vars        # local API_KEY / LINK_SIGNING_SECRET
npm run db:migrate:local
npm run dev                           # http://localhost:8787
npm test                              # 48 tests run inside the Workers runtime (vitest + local D1)
npm run typecheck
```

Browser end-to-end tests with a simulated Outlook (dashboard, compose pane, individual sends, on-send, read status, mobile handlers) and a smoke test for a deployed environment are in [`e2e/`](e2e/README.md).

Smoke test with curl:

```bash
KEY=dev-api-key-change-me
curl -s -X POST localhost:8787/messages -H "Authorization: Bearer $KEY" -H 'Content-Type: application/json' \
  -d '{"id":"test0123456789abcd","subject":"Hello","recipients":["a@example.com"],"links":["https://example.com"]}'
curl -s -o /dev/null -w '%{http_code} %{content_type}\n' -A 'Mozilla/5.0 (Windows NT 10.0) Chrome/130' \
  -H 'CF-Connecting-IP: 198.51.100.7' localhost:8787/o/test0123456789abcd.gif
curl -s localhost:8787/messages -H "Authorization: Bearer $KEY" | jq .
```

Locally, every request comes from the same IP as your API calls, so opens show up as `ignoredSenderOpens`. Set `SENDER_MATCH=off` in `.dev.vars` to see them recorded.

---

## 3. Outlook add-in

### Build and host

The add-in is a static site (`addin/dist/`) that must be served over HTTPS. Any static host works. Cloudflare Pages keeps everything in one account:

```bash
cd addin
npm ci
TRACKER_API_URL=https://outlook-tracker.<subdomain>.workers.dev \
ADDIN_PUBLIC_URL=https://outlook-tracker-addin.pages.dev/ \
  npm run build
npx wrangler pages deploy dist --project-name outlook-tracker-addin
```

* `ADDIN_PUBLIC_URL` replaces every `https://localhost:3000/` in `dist/manifest.xml`.
* `TRACKER_API_URL` is the default backend. Each user can change it under **Settings**.
* Add the add-in origin to the Worker's `ALLOWED_ORIGINS` and redeploy the Worker.

### Sideload for testing

1. Go to <https://aka.ms/olksideload>. Outlook on the web opens the **Add-Ins for Outlook** dialog.
2. **My add-ins → Custom Addins → Add a custom add-in → Add from File** → choose `addin/dist/manifest.xml`.
3. The add-in is installed for your whole mailbox. It shows up in Outlook on the web, new Outlook on Windows, Outlook on Mac, classic Outlook on Windows (which can take up to 24 hours because of caching) and **Outlook mobile**. Add-ins can't be sideloaded on mobile directly; this is Microsoft's documented way to test there. Restart the mobile app after sideloading.
4. Open the **Email Tracker** pane (**Tracked emails** while reading, **Tracking** while composing) → **Settings**. Enter the backend URL and API key and save. Settings are stored in your mailbox's roaming settings, so they apply on every client, including mobile.

To roll it out across your organisation, an admin uploads `dist/manifest.xml` in **Microsoft 365 admin center → Settings → Integrated apps → Upload custom apps**. This is required for on-send to fire automatically outside testing.

### Development loop

```bash
cd addin
npx office-addin-dev-certs install     # trust the localhost HTTPS certificate (once)
npm run dev-server                     # https://localhost:3000
# sideload addin/manifest.xml (the localhost one) as above
npm start                              # alternatively: auto-sideload into desktop Outlook (Windows/Mac only)
npm test                               # unit tests for the HTML pixel and link logic
npm run typecheck
npm run validate                       # Microsoft's online manifest validator
```

For a real end-to-end test, point the add-in at the **deployed** Worker, not `http://localhost:8787`. Recipients can't reach your laptop, and mail clients won't load images over plain `http`.

### Keeping it open: pinning and the dashboard

Outlook add-in buttons are tied to an email, so Outlook greys them out when no single email is open or selected. Two ways around that:

* **Pin the pane.** Open **Email Tracker**, then click the **pin** icon at the top of the pane. It then stays open as you move between emails (Outlook on the web, new and classic Outlook on Windows, Mac). Pinning applies separately to reading and composing.
* **Use the dashboard** at `/dashboard.html`. It's the same list as a normal web page, so it works with no email selected and outside Outlook, including on your phone (Share → Add to Home Screen). Enter the backend URL and API key once per browser; they're saved in that browser only.

Microsoft's "no item context" option (`SupportsNoItemContext`) isn't used. Per Microsoft's docs it doesn't work in Outlook on the web or new Outlook, and it would raise the add-in's minimum requirement set to 1.13, which risks hiding the add-in on mobile.

### End-to-end test checklist

| # | Client | Steps | Expected |
|---|---|---|---|
| 1 | Web / new Outlook | Compose to an external address you control, then Send | The email appears in **Tracked emails** as *Not opened* |
| 2 | — | Open it in a different mail app on another network (e.g. phone on cellular, Gmail web) | Gmail shows *Likely automated (Google image proxy)*. A desktop client on another network shows *Human*. |
| 3 | — | Open it in Apple Mail with Privacy Protection on | *Likely automated (Apple Mail Privacy Protection)* |
| 4 | — | Re-open the email in your own Sent Items | Not listed; adds to "open(s) from your own devices ignored" |
| 5 | Compose | **Tracking** pane → turn the switch off → Send | Not registered |
| 6 | Compose | Turn on **Rewrite links** in Settings, send an email with a link, click it | Click recorded and you land on the original URL |
| 7 | Mac (new UI) | Repeat 1 | Same as web |
| 8 | Classic Windows | Repeat 1 (Version 2206+) | Same as web. Otherwise use **Track this email** before Send. |
| 9 | iOS / Android | Settings → turn on mobile tracking → restart the app → new email → add recipients → send | The email appears with *Sent from Outlook mobile: send time is estimated* |
| 10 | Reply | Reply to a tracked email that the recipient answered | Only the new pixel is in the body; the quoted one is removed (desktop and web) |

---

## 4. Features

### Deals and engagement ranking
Give an email a **Deal / tag** in the compose pane (or add one later from the Emails tab). The **Deals** tab groups emails by deal and ranks recipients:

* Score per email: first human open 10, each further open +3 (up to 3), a low-confidence open alone 3, first human click 25, further clicks +5 (up to 2).
* Recency multiplier: activity in the last 2 days ×1, 7 days ×0.7, 30 days ×0.4, older ×0.2.
* An email sent to several people shares one pixel, so its points are split between them and the recipient is marked **Shared**.
* **Hot** ≥ 30, **Warm** ≥ 10, **Cold** > 0. It is a heuristic for prioritising follow-ups, not a measurement.

### Send individually (per-recipient tracking)
One email carries one pixel, so with several recipients you only learn that *someone* opened it. **Send individually** (compose pane) prepares one copy per recipient (To, Cc and Bcc; max 50), each with its own pixel and its own tracked links. Outlook only lets an add-in open a new pre-filled draft while you are *reading* an email, not while writing one, so there are two steps: **Prepare** in the compose pane, then click any email in your mail list and open the pane there: an **Individual copies** card has an **Open draft** button per recipient (and **Open all**). Send each draft and discard the original. The prepared copies wait in that browser only (not on the tracker) for up to a week. Opens, clicks and deal scores are then exact per person.

* Attachments are not copied to the new drafts; add them to each, or share files as links.
* By default your signature is left out of the copies, because Outlook normally adds the default signature to new drafts itself. Untick that option if your new drafts come up without a signature.
* Outlook on the web opens each draft as a pop-up window. If nothing opens, or **Open all** only opens one, allow pop-ups for Outlook in your browser, or use the per-recipient **Open draft** buttons.
* Bodies over about 30,000 characters can't be copied.
* Copies are hidden from lists until they are actually sent (their own on-send step, or the first open from outside your devices, confirms them).
* This uses Outlook's "open a new pre-filled message" function. It has been tested with a simulated Outlook only; check the first drafts carefully before relying on it.

### Never-track list
**Settings → Never-track list**: addresses (`counsel@lawfirm.com`) or whole domains (`regulator.gov`, which also covers subdomains). If any recipient matches, the email goes out with no pixel and no tracked links, nothing is stored, and Send individually skips that person. It is enforced by the backend, so it applies on desktop, web and mobile.

### Alerts and daily digest
* **Alerts**: the first human open and the first human click of each email (never for automated or low-confidence opens).
* **Digest**: once a day at your chosen hour and time zone: what was sent, opened and clicked in the last 24 hours, and emails sent 3–14 days ago that nobody has opened. Days with nothing to report are skipped. The **Digest** tab shows the same lists at any time.
* **Delivery**:
  * *Browser push notifications* from the dashboard. Open the dashboard on the device, go to **Settings → Notifications on this device → Turn on**. On iPhone/iPad, first use Share → **Add to Home Screen** and open it from there (Apple only allows push for installed web apps). Notifications are end-to-end encrypted (Web Push, RFC 8291); the VAPID key pair is generated on first use and kept in D1.
  * *Webhook* (optional): alerts and digests are POSTed as JSON with a `text` field, which Slack-style incoming webhooks display and automation tools (Power Automate, Zapier) can turn into an email or Teams message.
* There is no built-in email delivery: Cloudflare can only send email from a domain hosted on Cloudflare.

### Status inside Outlook
Open any tracked email you sent (for example in Sent Items) and open the pane: the **This email** tab shows its status, every open and click with confidence, and lets you set its deal tag. With the pane pinned it follows whichever email you select.

### Accounts (per-user keys)
The `API_KEY` secret is the owner/admin. Under **Settings → Team** the admin adds people; each gets a personal key (shown once) to paste into their own add-in or dashboard. Each account has its own emails, deals, signatures, never-track list, alert settings and "own devices" list. Removing a person deletes their data. To change the owner key, run `wrangler secret put API_KEY`.

### Colleagues are not tracked
An email that goes **only** to colleagues gets no pixel and no tracked links, and nothing is stored. A colleague is anyone on the domains in `ALLOWED_DOMAINS` (or in `INTERNAL_DOMAINS`, if that variable is set; set it to `none` to switch the rule off). An email that also goes to someone outside is tracked as usual, and **Send individually** leaves colleagues out. Each person can switch this off for themselves under **Settings → Never-track list, alerts and digest → Also track emails that go only to colleagues**.

### Custom tracking domain (optional)
By default pixel and link URLs use the Worker's `workers.dev` address, which contains the name of the Cloudflare account it runs on: a reader who hovers over a tracked link sees that name. To use your own domain:

1. The domain's DNS must be on Cloudflare. Add a custom domain for the Worker, e.g. `t.example.com` (Workers & Pages → outlook-tracker → Settings → Domains & Routes).
2. Set the `TRACKING_ORIGINS` variable in `backend/wrangler.jsonc` to a JSON map from sender domain to origin, with `*` as the default, e.g. `{"granadafunds.com":"https://t.granadafunds.com","*":"https://t.elgwailykamal.com"}`, and redeploy.

The API can stay on `workers.dev`; only the URLs inside emails change. Old emails keep working on the old address.

If the company domains' DNS is not on Cloudflare (2026-12-21: both are at GoDaddy), there are two ways without moving them:

* **A separate neutral domain.** Register or add one domain in the Cloudflare account, add it as a custom domain of the Worker, and set `TRACKING_ORIGINS` to `{"*":"https://<that domain>"}`. Links then show that domain for every sender.
* **A subdomain of each company domain** (links match the sender's own domain, which readers and spam filters trust most). This still needs one domain on Cloudflare as the base. In that domain turn on **SSL/TLS → Custom Hostnames** (Cloudflare for SaaS), add `link.<company domain>` as a custom hostname for each company, add a Worker route `*/*` for that zone, and at the company's DNS provider add the `CNAME` (and the verification `TXT`) records Cloudflare shows. Not yet tried on this deployment: check one tracked link end to end before setting `TRACKING_ORIGINS`.

Check before switching on: `curl -i https://<new origin>/health` must answer from the tracker. If `TRACKING_ORIGINS` names an origin that does not reach the Worker, every new tracked link breaks.

## 5. Limits, accuracy and privacy

* **One pixel per email.** With several recipients you can see that *someone* opened it, but not who, unless you use **Send individually**.
* **Images off means no open.** Many clients (classic Outlook by default, many corporate setups) don't load images until the reader allows it. *Not opened* means "no pixel load", not "unread". Link clicks are the stronger signal.
* **Proxies hide the reader.** Gmail, Apple and Yahoo fetch images from their own servers, so location and IP describe the provider, not the reader. Gmail opens are counted as human with medium confidence; Apple Mail Privacy Protection opens are only *Possibly opened*, because Apple downloads images even when nobody reads the email.
* **Microsoft networks are labelled automated.** This catches Defender for Office 365 / Safe Links scanning. It will also label a real reader on an Azure-hosted desktop (Windows 365, AVD) as automated. Remove that rule in `backend/src/classify.ts` if most of your recipients use cloud desktops.
* **Sender filtering can hide real opens, or count yours.** A recipient on your own network (same office, VPN, or the same app version on the same internet provider) is treated as you and ignored. Conversely, you re-reading Sent Items from a network the tracker hasn't seen you on yet (for example a phone on cellular before it has opened the add-in or dashboard there) is counted as an open. `SENDER_MATCH` changes the balance.
* **Push notifications depend on the device.** They need a browser that supports Web Push; on iPhone and iPad the dashboard must be installed to the Home Screen. Delivery to real devices has not been tested from the build environment.
* **Tested with a simulated Outlook.** The automated tests (`e2e/`) fake Outlook's API. On-send tracking, mobile signatures and From-switching have also been exercised in real Outlook clients; Send individually and the read-status tab have not yet.
* **Tracking may need consent.** Under GDPR / ePrivacy (UK and EU), tracking pixels can require the recipient's consent or at least a privacy notice. Check this with counsel before using it on counterparties, and use the never-track list for anyone who must not be tracked.

## Sign in with Microsoft

People can sign in with their work Microsoft account instead of pasting a key. It is switched off
until `MS_CLIENT_ID` is set on the backend; keys keep working either way.

**How it behaves**

- Settings > Connection shows **Sign in with Microsoft**. Inside Outlook it uses the account Outlook
  is already signed in with; on the dashboard it opens Microsoft's sign-in window.
- Anyone whose work sign-in name is on a domain in `ALLOWED_DOMAINS` gets a member account the first
  time they sign in. Other domains, personal Microsoft accounts and guest accounts are refused.
- If a key is already saved, the button reads **Connect my Microsoft account** and links that
  Microsoft account to the existing tracker account (emails and settings stay). One tracker account
  can have several Microsoft accounts, for example the same person in two organisations.
- The tracker stores the Microsoft tenant id, object id and sign-in name, and its own session token
  as a hash. It never sees a password and asks Microsoft for no mailbox access.
- A session unused for 180 days stops working. Removing a person in Settings > Team ends their
  sessions at once. Admins can make someone an admin or a member there.
- Outlook mobile and older Outlook for Windows pick the session up from the mailbox's roaming
  settings after one sign-in in Outlook on the web or the new Outlook.

**One-time setup (the owner does this; about five minutes)**

1. Go to <https://entra.microsoft.com> > Applications > App registrations > New registration.
2. Name: `Email Tracker`. Supported account types: **Accounts in any organizational directory
   (multitenant)**.
3. Redirect URI: platform **Single-page application**, value
   `https://<add-in host>/auth-redirect.html`. Register.
4. In Authentication, add a second Single-page application redirect URI:
   `brk-multihub://<add-in host>` (this is what lets Outlook sign in without a pop-up).
5. Copy the **Application (client) ID** from the Overview page into `MS_CLIENT_ID` in
   `backend/wrangler.jsonc`. It is not a secret.
6. Export the live database, apply migration `0006_microsoft_sign_in.sql`, deploy the backend and
   the add-in, run the smoke test.
7. Each organisation's admin may be asked to approve the app the first time someone from that
   organisation signs in. The app asks only for sign-in (`openid`, `profile`).

No client secret is needed and none should be created.

## Claude connector

Lets Claude work with your Email Tracker: ask who opened or clicked, summarise a deal, list who
needs a follow-up, and track link clicks on emails Claude sends for you. Off unless
`MCP_RESOURCE_URL`, `CONNECT_PAGE_URL` and the `OAUTH_KV` binding are set on the backend. It needs
"Sign in with Microsoft" (above) or a key.

**Add it to Claude**

- claude.ai or the desktop app: Customize > Connectors > Add custom connector. Name `Email Tracker`,
  URL `https://<backend host>/mcp` (exactly, including `/mcp`). Claude opens the tracker's approval
  page: sign in if asked, check the account named on the page, press **Allow**.
- Claude Code: `claude mcp add --transport http email-tracker https://<backend host>/mcp`, then
  `/mcp` in a session to sign in.

**What Claude can and cannot do**

| Tool | What it does |
|---|---|
| `prepare_tracked_email` | Registers an email Claude is about to send and returns the body with links swapped for tracked links |
| `cancel_tracked_email` | Removes a prepared email that was not sent (Claude-prepared ones only) |
| `list_tracked_emails`, `get_email_status` | Your tracked emails and each one's opens and clicks |
| `deal_summary`, `follow_ups` | Deals with ranked recipients; the digest and who needs a follow-up |

It cannot read your mailbox, send email through the tracker, change settings or see other people's
emails. A connector token opens `/mcp` only; it is not accepted by the rest of the API.

**Limits to know**

- **Emails Claude sends directly record link clicks, not opens.** Mail connectors remove images, and
  opens need the tracking image. Such emails show "Sent by Claude · clicks only" and "No clicks yet"
  instead of "Not opened". An email Claude drafts and you send from Outlook on a computer is tracked
  in full by the add-in.
- A click in the first seconds after sending is treated as a scanner, as for every email.
- The never-track list applies: Claude is told to send the original, untracked.
- At most 200 emails a day per person can be prepared through Claude.
- If Claude prepares an email and then does not send it, it stays listed until cancelled or deleted.
- Access lasts while the connector is used; unused for 60 days it must be approved again. Removing
  a person from the team cuts their connector off at once.

**How the sign-in works** (`backend/src/connector.ts`): Claude registers itself, sends the browser
to `/authorize`, the tracker parks the request for ten minutes and shows `connect.html` on the
add-in's site, and only when the signed-in person presses Allow does Claude get a token, bound to
that one tracker user. Tokens and registered clients are kept in the `OAUTH_KV` store as hashes.

## Security notes

A full review was done on 2026-11-28 (three independent readers, findings verified against the code). What was fixed, and what to know:

- **Joining by invitation.** When an admin adds a person with an email address, that address is kept as an invitation that only the admin route can set. A first Microsoft sign-in is matched against invitations only, never against the email a person can edit on their own account, and an invitation is used once.
- **Connector clients.** Only Claude's callback addresses (`https://claude.ai/api/mcp/auth_callback`, `https://claude.com/api/mcp/auth_callback`) and apps on the person's own computer (`http://localhost`, `http://127.0.0.1`) can register or start a connection. The approval page shows where the browser will be sent and warns against approving a link someone else sent.
- **Connected apps.** Settings > Connected apps lists every app a person has allowed and disconnects one at once. Removing a person or replacing their key disconnects their apps and ends their Microsoft sign-ins.
- **What Claude is given.** Tool results never include a recipient's IP address or browser description. Subjects, addresses, link targets and network names are stripped of control characters, length-limited, and labelled as third-party data that must not be followed as instructions.
- **Diagnostics.** Reports carry counts, never recipients or subjects; every email address and every deal or signature path is redacted before sending, and each handler starts a fresh trace. Reports sent before this fix are purged after the usual seven days.
- **Backend URL.** Must be https (http only for a tracker on the same computer). Changing it clears the saved key or sign-in instead of sending it to the new address. The tracking image address returned by the tracker is validated before it is put into an email.
- **Tracking events.** At most 500 opens and 500 clicks are stored per email; further hits still get the image or the redirect but are not recorded.
- **Sign-in tokens.** A Microsoft sign-in token older than ten minutes, or one that is an access token, is refused. Unknown signing keys trigger at most one refresh from Microsoft every five minutes.
- **Browser protections.** The dashboard, the approval page and the sign-in return page cannot be embedded by other sites.

Known and accepted, or still open:

- An admin can read a member's data by issuing them a new key. There is no audit trail.
- Sign-ins last while in use (180 days idle). A person disabled at Microsoft keeps tracker access until an admin removes them in Settings > Team.
- No rate limiting on the public endpoints (`/o/`, `/l/`, `/auth/*`, `/register`, `/authorize`). Add Cloudflare rate-limiting rules if abuse appears.
- No Content-Security-Policy yet; it needs testing against Outlook, Office.js and Microsoft sign-in before it can be enforced.
- The key or sign-in for a mailbox is stored in that mailbox's Outlook roaming settings, so anyone with full access to the mailbox can read it.
- `secrets.local.txt` and `backup-*.sql` live in the project folder (ignored by git). Keep them out of anything that uploads the folder.
- This repository is public and names the tenants, domains, account ids and test addresses used.
