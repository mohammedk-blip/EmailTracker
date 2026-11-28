# Real-Outlook findings

Written by the local Claude Code session on the owner's Mac. Newest work is described per roadmap item;
the numbered sections below follow the "What to find out" list in `REAL-OUTLOOK-TESTS.md`.

- Client for everything below unless stated: Outlook on the web (`outlook.office.com`, which redirects to
  `https://outlook.cloud.microsoft/mail/`) in the Claude desktop app's built-in browser (Chromium 156), macOS,
  mailbox `mohammed@granadafunds.com`, 2026-11-28.
- Screenshots are kept on the Mac in `docs/real-outlook-screenshots/` and are **not** committed: the
  repository is public and some show the owner's inbox.
- Driving the pane from that browser: clicks inside the add-in's iframe only land at the browser pane's own
  size (not while a larger viewport is emulated), and the iframe's console and network log cannot be read.
  That is what roadmap item B1 was for.

## B1. The pane now reports its own errors (done 2026-11-28)

After deploying `addin/src/shared/report.ts`, repeating the failing **Open draft** click from section 1
produced this row in the live `diag` table (shortened), with no screenshots needed:

```json
{ "handler": "pane-error", "where": "compose.individual.openDraft",
  "error": { "message": "r.displayNewMessageForm is not a function", "name": "TypeError" },
  "index": 0, "of": 2,
  "trace": ["… 28687ms start fetch POST /messages/batch", "28806ms fetch status 201",
            "36280ms openCompose: async=undefined sync=undefined"],
  "client": { "surface": "pane-compose", "host": "Outlook", "platform": "OfficeOnline", "version": "0.0.0.0" } }
```

`sessionData.getAsync tracker.tag` and `tracker.links` show as `fail` in the trace; that is the normal
"key not set yet" answer, not a fault.

## A1. Send individually: fixed, confirmed in Outlook on the web (2026-11-28)

Section 1 below has the original failure. After the fix (prepare while composing, open while reading):

**Claude app's built-in browser, `mohammed@granadafunds.com`**
- Compose pane → Prepare 2 drafts → card: "2 tracked copies are saved and waiting. Outlook can't open new drafts while you are writing an email, so: click any email …".
- Sent Items → an email → pane: card "2 tracked copies are ready …" with **Open draft** per recipient. So the saved copies do carry from the compose pane to the read pane.
- **Open draft**: Outlook accepted the call (tick, "Open again") and tried to open a **pop-up window**, which that browser blocks unless a person clicked. Later clicks there were reported by the pane as `individual.openDraft: An internal error has occurred.` (`async=function sync=function`). That browser cannot be used for this step.

**The owner's Chrome, `mohammed@elgwailykamal.com`** (pane pinned for reading)
1. New mail to both test addresses, subject `Local test individual 06:27`, signature present → Prepare 2 drafts → same "saved and waiting" card.
2. Clicked a sent email: the pane stayed open and showed the card with both recipients.
3. **Open draft** (first recipient): tick shown; Drafts count went 7 → 8. The new draft: To `mohammedK@gmail.com` only, body intact, **one** signature block ("Book time to meet with me", added by Outlook; ours was left out by the default option), **exactly one** image matching `/o/<id>.gif` (1×1), no Cc.
4. Sent it: no "Email Tracker is taking longer than expected" dialog. `diag`: `onMessageSend … outcome: tracked <same id>`, 418 ms.
5. **Open all** (one recipient left): second draft created, To `contact@granadafunds.com` only, one signature, one pixel. Sent, no dialog.
6. Tracker: both rows `source: individual`, `state: sent`, same `group_id`. Sent Items shows both; the pane shows each as "Not opened" with an **Individual** badge.
7. Discarded the original; "Finished: remove from here" cleared the card.

Not established: whether a separate compose window appeared on screen for each draft (the automation only sees its own tab; the drafts were found in Drafts either way), and **Open all** with two or more unopened copies.

Worth knowing: right after a copy is sent, Outlook brings the original two-recipient draft back with the Send button where the pointer already is, so a second click would send the untracked original to everyone.

## 1. "Send individually" — root cause found

**Result: `Open draft` fails immediately with `n.displayNewMessageForm is not a function`. No window or tab opens. It is not a pop-up blocker.**

### What I did and saw

1. **New mail.** The Email Tracker pane was already pinned and opened by itself in compose mode (tabs: This email, Emails, Deals, Digest, Settings).
2. Recipients `mohammedk@gmail.com` and `contact@granadafunds.com` (Outlook resolved the second to the display name "Granada Ventures"), subject `Local test individual 05:35`, one-line body. The default signature was present (`id="Signature"`, a "Book time to meet with me" Bookings block with one image).
3. **Create individual drafts…** → pane showed: "This prepares 2 separate drafts of “Local test individual 05:35”, one each to: mohammedk@gmail.com, contact@granadafunds.com. …". Checkbox "Leave my signature out of the copies" left ticked (default).
4. **Prepare 2 drafts** → after about 2 seconds: "2 tracked copies are ready. Open each draft, check it, and send it. When you're done, discard this original." No "Skipped" line, no error bar. So the backend batch call succeeded (two more unsent copies are now registered).
5. **Open draft** (first recipient) →
   - No new compose window, no new tab (browser tab list unchanged), no pop-up-blocked indicator.
   - Text next to the recipient, exactly: `mohammedk@gmail.com · n.displayNewMessageForm is not a function`
   - The button stayed "Open draft" (no ✓).
6. **Open all** → the second recipient got the same error, exactly: `contact@granadafunds.com · n.displayNewMessageForm is not a function`. Still no window or tab.
7. Step 4 of the test plan (check body, signature, pixel, send, "taking longer than expected" dialog) could not be done because no draft ever opened.
8. Discarded the original draft (Discard → OK). Drafts count went from 16 to 15.

### What the error means

In `addin/src/shared/individual.ts` (`openCompose`, lines 36–50):

- `typeof mb.displayNewMessageFormAsync === "function"` was **false** (otherwise the async branch would have run and any error would be Outlook's own message).
- The fallback `mb.displayNewMessageForm(params)` then threw a `TypeError` because that is **also undefined**. `n` is the minified `Office.context.mailbox`.

So in Outlook on the web, **in compose mode, `Office.context.mailbox` has neither `displayNewMessageFormAsync` nor `displayNewMessageForm`.**

Microsoft's reference agrees (learn.microsoft.com, `Office.Mailbox`, preview view, page last updated 2026-06-26):

| Method | API set | Applicable Outlook mode |
|---|---|---|
| `displayNewMessageForm` | Mailbox 1.6 | **Read** |
| `displayNewMessageFormAsync` (both overloads) | Mailbox 1.9 | **Read** |

Neither is listed for Compose. The feature's button lives in the compose pane, so it can never work as written.

Why the automated tests passed: the simulated Outlook in `e2e/lib.js:57` provides `displayNewMessageFormAsync` in every context, including compose.

### Console and network

- The pane is a cross-origin iframe; this browser tooling could not read the iframe's own console or network log. The error is caught in `ComposePanel.tsx` `openOne` and shown in the pane, so nothing would have been logged to the console anyway.
- The top-level Outlook page's console had only Outlook's own noise (404s, a CSP block of `js.monitor.azure.com`, a CORS failure on `outlook.office365.com/connectors/autodiscover`). Nothing mentioned the add-in.

### Smaller observation (same test)

When the two addresses were in the To line only as typed text that Outlook had not yet turned into recipient chips, **Create individual drafts…** answered: "Add at least two recipients (To, Cc or Bcc) to send individually." This happened because of how the automation typed; a person normally gets chips. It does mean unresolved text in To/Cc/Bcc is not counted, and the message appears at the very bottom of the pane, below the fold in a short pane, so the click can look like it did nothing.

### Ideas for the fix (not tested)

- Open the copies from a context where the function exists (a read-mode pane), or
- stop relying on `displayNewMessageForm*` for this feature and create the per-recipient drafts another way.
- Whatever is chosen, make the e2e fake leave these two methods out in compose mode so the test would have caught this.

### Screenshots (`docs/real-outlook-screenshots/`)

- `01-unresolved-recipients-message.jpg` — the "Add at least two recipients" message
- `02-two-copies-ready.jpg` — "2 tracked copies are ready"
- `03-open-draft-error.jpg` — error after **Open draft**
- `04-open-all-error.jpg` — both errors after **Open all**
- `05-full-window-both-errors.jpg` — whole Outlook window with the draft and both errors

## 2. Notifications — partly run; the owner's original failure is NOT reproduced yet

**Result so far: tested only in the Claude desktop app's built-in browser, where notification permission is already "denied" before anything is clicked. That is a limit of that browser, so it does not explain what the owner saw earlier. A run in the owner's everyday Chrome is still needed and is waiting on the owner pasting the API key there.**

### Run A — Claude desktop app's built-in browser (the owner opened the dashboard here; key already saved)

- User agent: `Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Claude/7.37095.0 Chrome/156.0.8078.100 Safari/537.36`
- Before clicking: `serviceWorker`, `PushManager` and `Notification` all exist, secure context is true, `Notification.permission === "denied"`, no service worker registered.
- Settings → **Notifications on this device** showed: "Not turned on for any device yet."
- Clicked **Turn on notifications on this device** →
  - Message shown, exactly: "Notifications were not allowed. Enable them for this site in your browser or phone settings."
  - `Notification.permission` still `"denied"`; because it was denied beforehand, the browser would not have shown a permission prompt.
  - No service worker was registered and no `/push/…` request was made. This matches `addin/src/shared/push.ts` `enablePush`: it throws at the permission check (line 51) before `registration()` and `getPushKey()`.
  - Console: only `Unable to notify the host about Office.js runtime information: TypeError: OSF.OUtil.externalNativeFunctionExists is not a function` (warn) and `Warning: Office.js is loaded outside of Office client` (log). No errors.
- **Send a test alert** was not clicked, because notifications did not turn on.

### Run B, first attempt — no API key saved in Chrome

- Opening `dashboard.html` there went straight to Settings → Connection with the backend URL filled in and the **API key box empty**. The dashboard stores its key per browser (as the README says), so this Chrome has never had a key saved for the dashboard, or its site data was cleared.
- Stopped there, per the rules (only the owner pastes the key).

### Run B — the owner's everyday Chrome (done later the same day)

- After the owner pasted the key and turned notifications on themselves: `Notification.permission === "granted"`, service worker `activated` for the add-in's origin, a push subscription exists, and Settings shows `On for: Mac · Chrome (last delivered Nov 28, 2026, 6:18 AM)`.
- **Send a test alert** → "Test sent to 1 of 1 device(s)."; the line changed to `last delivered Nov 28, 2026, 6:33 AM`. Whether the macOS banner showed is for the owner to confirm (the session cannot see the screen).

So turning notifications on works in a normal browser; it fails only where the browser refuses permission without asking.

A second test alert (6:52 AM) was also accepted, but the owner saw no banner either time. Asking Chrome what it is showing (`registration.getNotifications()`) listed the pushed alert ("Email Tracker | Notifications are working. You'll be told when a tracked email is opened or a link is clicked.") and a locally raised one. So delivery works all the way into Chrome; the banner is being held back by macOS (Chrome's notifications off or a Focus mode).

Confirmed: after the owner allowed Google Chrome under System Settings → Notifications, the third test alert (6:54 AM) showed as a banner.

### Note for the code owner

The message "Notifications were not allowed…" is shown both when the user declines the prompt and when the browser blocks the request without ever asking (as here). If the owner originally saw this same message, the first thing to find out is which browser they were in, and whether it was the dashboard page or the Outlook add-in pane (the pane is an iframe, where browsers do not offer the permission prompt).

### Screenshots

- `06-notifications-not-allowed-builtin-browser.jpg` — Run A result
- `07-chrome-dashboard-no-key.jpg` — Run B, empty API key box

## 3. "This email" tab — works as expected

Outlook on the web, mailbox `mohammed@granadafunds.com`, 2026-11-28 about 06:05. The pane is not pinned in read mode, so it was opened each time with Apps → Email Tracker.

**Sent email** — Sent Items → `Cowork NEW-GF 22:06` → pane → **This email** showed:

- `Cowork NEW-GF 22:06`
- `To mohammedk@gmail.com · sent Nov 27, 2026, 10:06 PM`
- Badge `Opened (medium confidence)` and `1 open`
- `First opened Nov 27, 2026, 10:10 PM`
- `Sent from Outlook mobile: send time is estimated.`
- `2 open(s) from your own devices ignored.`
- One entry: badge `Human · medium confidence`, `Open · Nov 27, 2026, 10:10 PM`, `Opened in Gmail (Google hides the reader's location)`, `US · Google LLC · 192.178.11.131`
- A `Deal / tag` box with `Save tag` (disabled while empty), `Delete`, and `Refresh`.

**Received email** — Inbox → a Substack newsletter → pane → **This email** showed, exactly: "This email isn't tracked. Tracking status appears here for emails you sent with tracking on (open one from Sent Items)." plus `Refresh`.

Small things noticed:

- Long lines break in the middle of words in the narrow pane (`estimate` / `d.`, `loc` / `ation`).
- The pane closes when the folder changes (it is not pinned for reading), so "select a received email" needs the pane reopened.
- The owner should confirm whether `Cowork NEW-GF 22:06` really was sent from Outlook mobile; the pane says so.

Screenshots: `08-this-email-tab-sent-cowork.jpg`, `09-this-email-tab-received-not-tracked.jpg`.

## 4. Click from another network — not run yet

## Redesign check (B6), 2026-11-28

Live dashboard with the owner's real data, built-in browser: Emails, Deals, Digest and Settings tabs look as designed at desktop and phone width; Cormorant Garamond and Inter load from Google Fonts; tooltips appear on hover; no sideways scrolling at 375px. Pane in Outlook on the web (Granada mailbox, Sent Items, `Cowork NEW-GF 22:06`): same look, the "Individual copies" card and the tracking card render correctly.

Found and fixed (deployed, smoke test 15/15):

- The dashboard stayed light on a device set to dark. It now follows the device setting. The pane inside Outlook follows Outlook's theme only; Outlook on the web does not report one, so the pane is light there.
- In the pane (about 400px wide here) the fifth tab, Settings, was cut off. Tabs now wrap onto a second row.
- "1 emails" on the Deals tab and "4 open(s)" in the email card now read "1 email" and "4 opens".

A leftover test "Individual copies" card ("Local test individual 06:23") in this browser for the Granada mailbox was removed with "Remove copies" on the owner's say-so; the pane then showed only the tracking card.

## Sign in with Microsoft (B7), 2026-11-28

Dashboard, built-in browser, owner signed in with a key: **Connect my Microsoft account** opened Microsoft's sign-in, the owner chose the ElGwaily Kamal account, and the page showed "mohammed@elgwailykamal.com is now connected to your account. This browser no longer needs the key." and "Signed in with Microsoft as mohammed@elgwailykamal.com". On the tracker: one identity linked to the `owner` account, one session labelled "Dashboard", still a single user. The Emails tab still shows the same 18 sent / 11 read / 1 clicked, so the session sees the owner's existing data. The sign-in pop-up was not blocked here.

Not yet tried: the Granada account (may need a Granada admin's approval the first time), the pane in Outlook on the web, Outlook for Mac, iPhone, and a brand-new person joining.

Pane in Outlook on the web, Granada mailbox, same day: **Connect my Microsoft account** connected without a pop-up or an admin-approval prompt (nested app authentication works in Outlook on the web) and showed "mohammed@granadafunds.com is now connected to your account. This mailbox no longer needs the key." On the tracker: two identities (ElGwaily Kamal and Granada Funds organisations) on the one `owner` account, two sessions ("Dashboard", "Outlook · Mohammed@granadafunds.com"), still one user. Wording fixed afterwards: the "Signed in with Microsoft as ..." line named the account's first address (elgwailykamal.com) inside the Granada mailbox; it now names the mailbox.

### More sign-in checks, 2026-11-28 (after the merge)

- **ElGwaily Kamal mailbox, pane in Outlook on the web (Chrome):** Connect my Microsoft account took about 12 seconds on "Signing in…", no pop-up, then "mohammed@elgwailykamal.com is now connected to your account. This mailbox no longer needs the key."
- **Outlook for Mac 16.115.2, Granada mailbox:** nothing was pressed there. The pane opened on a sent email with the new look, the "This email" tab showed the tracking card (A4 on Mac confirmed), and Settings > Connection read "Signed in with Microsoft as mohammed@granadafunds.com. This applies to this mailbox in every Outlook app." So the session roams from Outlook on the web to Outlook for Mac. The Email Tracker toolbar button is greyed until an email is selected; the first click right after selecting one did nothing, the second opened the pane.
- **iPhone:** not checked. iPhone Mirroring showed "iPhone in Use"; the phone has to be locked first.
- **A new person joining:** not checked for real. It needs someone other than the owner with an account on an allowed domain. Covered by automated tests only.

- **iPhone (Outlook 16.112, via iPhone Mirroring), later the same day:** new email, From switched from Gmail to mohammed@granadafunds.com: the signature appeared and the tracker logged `onMessageFromChanged ... started tracking ... POST /messages 201` in 242 ms under the owner account. So tracking on the phone still works after the sign-in change. It does not show whether the phone used the roamed session or the old key, since both are valid. The empty draft was closed without sending.

## Claude connector (B8), 2026-11-28

Live checks with a throwaway client ("Connector dry run", redirect to localhost): `POST /mcp` without a token returns 401 with a `resource_metadata` pointer; both discovery documents are served; `/authorize` sends the browser to `connect.html`, which showed "Connector dry run wants to connect to your Email Tracker account mohammed@elgwailykamal.com", the three things it could do, what it cannot do, and "you will be sent back to localhost:8976". **Cancel** went to `localhost:8976/callback?error=access_denied&state=dry` with no code. Allow was not pressed: the first real approval is the owner's, from Claude.

**First real connection from claude.ai, same day.** The owner's first attempt showed Claude's own "Error Starting Authentication ... couldn't be confirmed" page; Claude had registered twice but no approval request reached the tracker. The cause was not established (best guess: the sign-in opened in a browser without the Claude session that started it). The next attempt worked. The tracker's request log, in order: `POST /mcp 401`, both discovery documents `200`, `POST /register 201`, `GET /authorize 302`, `GET /auth/connector 200`, `POST /auth/connector 200` (Allow), `POST /token 200`, then from Claude: `POST /mcp 400`, `200`, `202`, `200`. The 400 is Claude trying the newest protocol version (2026-07-28) first; it falls back to the version the tracker speaks and then initialises and lists the tools. One grant and one token exist, for the `owner` account.

Claude Code 2.1.114 on the Mac was also pointed at the connector (`claude mcp add --transport http --scope local email-tracker .../mcp`, local to this project). It found the discovery documents, registered, and reports "Needs authentication"; finishing needs `/mcp` typed in an interactive Claude Code session, which was not done. Remove with `claude mcp remove "email-tracker" -s local`.

Not yet done: asking Claude a question that calls a tool, and a real tracked send.

**First real tool call, same day.** In a new claude.ai chat (Chrome): "Using the Email Tracker connector, which of my tracked emails were clicked? List the subject, recipient and when." Claude chose `list_tracked_emails`, showed its own permission prompt (the owner pressed Allow once), and answered: one of 18 tracked emails has a click, "Local test open alert 06:57" to mohammedK@gmail.com, sent 6:57 AM and clicked 7:02 AM ET, high confidence a real person, on a US AT&T network, on the signature's booking link, plus two medium-confidence opens through Google's image proxy; of the rest 10 opened, 6 not opened, 1 automated-only. All of that matches the dashboard (18 sent, 11 read, 1 clicked). The tracker logged the call as `POST /mcp 400` (newest protocol tried first), `202`, `200`, `200`. One inaccuracy in Claude's answer: it said all 18 were sent "today", but some were sent late on Nov 27 Eastern; the tools return times in UTC, so giving times in the user's time zone would avoid this.

Not yet done: a real tracked send through Claude.
