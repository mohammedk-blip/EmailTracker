# Handoff: test the add-in in real Outlook on the owner's Mac

You are a Claude Code session running **locally on the owner's Mac**. The add-in and backend in this
repo were built and deployed from a cloud session that cannot reach a real Outlook. Your job is to
**observe what real Outlook does** in the cases below and write down exactly what you see. The owner is
new to Claude Code and non-technical: explain each step in plain words and ask before anything unusual.

Read `README.md` first for what the product does. Everything is on the branch
`claude/outlook-email-tracking-zmyvdn` (the `main` branch is nearly empty).

## What is already live (do not redeploy)

| Part | URL |
|---|---|
| Backend (Cloudflare Worker) | https://outlook-tracker.mohammedk.workers.dev |
| Add-in pane + dashboard | https://outlook-tracker-addin.mohammedk.workers.dev (`taskpane.html`, `dashboard.html`) |

The add-in is already installed in the owner's mailboxes (`mohammed@elgwailykamal.com`,
`mohammed@granadafunds.com`) and already has its API key saved. You do not need the key.

## Rules

- **Diagnose and report only.** Do not deploy, do not run `wrangler`, do not change the live backend,
  and do not push commits unless the owner asks.
- Only send email to the owner's own addresses: `mohammedk@gmail.com` and `contact@granadafunds.com`.
- Never type, read out, copy or change the API key or backend URL in the add-in's Settings. If a
  screen asks for a key, stop and ask the owner to paste it themselves.
- The owner signs in to Microsoft and Google themselves, in a browser window they can see. Never ask
  for passwords or codes in chat.
- If something fails, do not retry more than once. Record what happened and move on.

## How to drive Outlook

Use Outlook on the web (https://outlook.office.com) in a **visible** browser window on the Mac.

- If this session has its own browser-control or computer-use capability, use that.
- Otherwise use Playwright in headed mode with a persistent profile, so the owner signs in once:
  `chromium.launchPersistentContext('<a folder outside the repo>', { headless: false })`.
  This needs Node.js on the Mac (`node -v`); if it is missing, tell the owner and help them install
  the LTS version from nodejs.org before continuing. If Microsoft refuses to sign in inside the
  automated browser, say so and fall back to asking the owner to click while you read the screen.
- The add-in pane is an iframe served from `outlook-tracker-addin.mohammedk.workers.dev`. Capture that
  frame's **console messages and failed network requests**: they are the main evidence wanted.

To open the pane: open or compose an email, then the **Apps** button (or **…**) above the message →
**Email Tracker** → **Tracked emails** (reading) or **Tracking** (composing).

## What to find out

### 1. "Send individually" fails after the copies are prepared (most important)
Known so far: the backend registered both copies, but no draft was ever sent.

1. New mail to both `mohammedk@gmail.com` and `contact@granadafunds.com`, subject `Local test individual <time>`,
   a short body, with the signature present.
2. Pane → **Create individual drafts…** → **Prepare 2 drafts** → **Open draft** for the first recipient.
3. Record: Did a new compose window or tab open? Was a pop-up blocked? What text appeared in the pane
   next to the recipient (an error is shown after `·`)? What did the console say?
   The code is `addin/src/shared/individual.ts` (`openDraft` → `Office.context.mailbox.displayNewMessageFormAsync`)
   and `addin/src/taskpane/components/ComposePanel.tsx`.
4. If a draft does open: is the body intact, is the signature there once, twice or not at all, and is
   there exactly one image whose address contains `/o/` and ends in `.gif`? Send it and note whether
   the "Email Tracker is taking longer than expected" dialog appears.
5. Also try **Open all**, and note whether the second window opens.
6. Discard the original two-recipient draft.

### 2. Notifications could not be turned on
1. Open https://outlook-tracker-addin.mohammedk.workers.dev/dashboard.html in the owner's normal
   Chrome (not an automated profile if possible; notification permission behaves differently there).
   If it asks for an API key, the owner pastes it under Settings → Connection → Save.
2. Settings → **Notifications on this device** → **Turn on notifications on this device**.
3. Record the exact message shown, whether Chrome asked for permission, and any console error.
   The code is `addin/src/shared/push.ts` and `addin/src/dashboard/sw.js`.
4. If it turns on, click **Send a test alert** and record whether a macOS notification appears
   (System Settings → Notifications → Google Chrome must be allowed).

### 3. "This email" tab
Open a sent email whose subject starts with `Cowork` in Sent Items, open the pane, and record what the
**This email** tab shows (expected: subject, recipients, a status badge and a list of opens). Then
select a received email (expected: "This email isn't tracked."). Code: `addin/src/taskpane/components/ReadPanel.tsx`.

### 4. A click from another network (optional)
Clicks from the owner's own devices are ignored on purpose. If the owner can open a tracked email on a
phone using mobile data and tap the link, a click should then appear in the pane's **Emails** tab.

## What to hand back

Write your findings to `docs/real-outlook-findings.md` in this folder (do not commit it unless asked):
for each numbered item, what you did, what you saw, exact error text, console output, and screenshots'
file names if you took any. Then show the owner the file's contents so they can paste them into the
cloud session that owns the code, which will make the fixes and redeploy.
