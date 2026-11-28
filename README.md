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

| Method | Path | Auth | Purpose |
|---|---|---|---|
| `POST` | `/messages` | `Authorization: Bearer <API_KEY>` | Register a sent email: `{ id?, subject, recipients[], sender?, sentAt?, source?, links?[] }`. Returns `{ id, sentAt, pixelUrl, trackedLinks }`. Calling it again with the same `id` updates the record. |
| `GET` | `/messages?limit=&offset=&sender=` | API key | List emails with their opens, clicks and a summary (`status`: `not_opened` / `automated_only` / `opened` / `clicked`). |
| `GET` | `/messages/:id` | API key | One email. |
| `PATCH` | `/messages/:id` | API key | Update `subject`, `recipients` or `sentAt` (used by the mobile flow). |
| `GET` | `/o/:id.gif` | none | Returns a 1×1 transparent GIF with no-cache headers and logs the open in the background. Unknown ids still get the GIF. |
| `GET` | `/l/:id?u=<url>&s=<sig>` | none | Logs the click, then `302` redirects to `u`. `s` is an HMAC of `id + url`. Unsigned or altered links get a `400`, so the endpoint can't be abused as an open redirect. |
| `GET` | `/health` | none | Liveness check. |

**Open and click classification.** The first matching rule wins and its reason is stored:

| Reason | Signal |
|---|---|
| `apple_mpp` | User agent is exactly `Mozilla/5.0`, or the network belongs to Apple (Apple Mail Privacy Protection prefetch) |
| `google_image_proxy` / `yahoo_image_proxy` | `GoogleImageProxy` / `ggpht.com` / `YahooMailProxy` in the user agent |
| `security_scanner:<vendor>` | Mimecast, Proofpoint, Barracuda, Cisco/IronPort, Trend Micro, Sophos or Forcepoint in the user agent or network owner. **Microsoft-owned networks** are treated as Defender / Safe Links scanning. |
| `bot_user_agent` / `empty_user_agent` | Crawlers, link-preview fetchers, `curl`, `python-requests`, etc. |
| `too_soon_after_send` | Open or click less than `AUTOMATED_WINDOW_SECONDS` (10) after `sentAt` |

"Network owner" means Cloudflare's `request.cf.asOrganization` for the caller's IP.

**Opens from the sender are dropped.** Every authenticated API call records the caller's IP and user agent. Pixel hits that match either one (`SENDER_MATCH=ip_or_ua`, within `SENDER_FINGERPRINT_DAYS`) aren't stored, so you re-reading your Sent Items isn't counted. They only add to `ignoredSenderOpens`.

**Retention.** A daily cron (`17 3 * * *`) deletes emails, opens and clicks older than `RETENTION_DAYS` (90), and sender fingerprints older than 30 days.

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
npm test                              # 20 tests run inside the Workers runtime (vitest + local D1)
npm run typecheck
```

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

## 4. Limits, accuracy and privacy

* **One pixel per email, not per recipient.** With several recipients you can see that *someone* opened it, but not who.
* **Images off means no open.** Many clients (classic Outlook by default, many corporate setups) don't load images until the reader allows it. *Not opened* means "no pixel load", not "unread". Link clicks are the stronger signal.
* **Proxies hide the reader.** Gmail, Apple MPP and Yahoo fetch images from their own servers, so location and IP describe Google or Apple, not the reader. Apple MPP fires even when nobody reads the email.
* **Microsoft networks are labelled automated.** This catches Defender for Office 365 / Safe Links scanning. It will also label a real reader on an Azure-hosted desktop (Windows 365, AVD) as automated. Remove that rule in `backend/src/classify.ts` if most of your recipients use cloud desktops.
* **Sender filtering by IP can hide real opens.** If you and the recipient share a public IP (same office, VPN, carrier-grade NAT), their opens are ignored. Use `SENDER_MATCH=ip` to match on IP only, or `off` to keep everything.
* **One shared API key.** Anyone with the key can read every tracked email. The task pane's *Only mine* filter is a convenience, not access control. For a team, give each person their own deployment, or add per-user keys before sharing one backend.
* **Tracking may need consent.** Under GDPR / ePrivacy (UK and EU), tracking pixels can require the recipient's consent or at least a privacy notice. Check this with counsel before using it on counterparties, and say so in your email footer or privacy policy where required.
