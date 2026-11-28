# Handoff: test in real Outlook and continue development from the owner's Mac

You are a Claude Code session running **locally on the owner's Mac**. The add-in and backend in this
repo were built and deployed from a cloud session that cannot reach a real Outlook. You can. Your job
is to **observe what real Outlook does**, fix what is broken, and keep developing from here. The owner
is new to Claude Code and non-technical: explain each step in plain words and ask before anything unusual.

Read `README.md` first for what the product does. Everything is on the branch
`claude/outlook-email-tracking-zmyvdn` (the `main` branch is nearly empty), with an open draft pull
request: https://github.com/mohammedk-blip/EmailTracker/pull/1. Keep committing to that branch.

## What is already live

| Part | URL |
|---|---|
| Backend (Cloudflare Worker) | https://outlook-tracker.mohammedk.workers.dev |
| Add-in pane + dashboard | https://outlook-tracker-addin.mohammedk.workers.dev (`taskpane.html`, `dashboard.html`) |

The add-in is already installed in the owner's mailboxes (`mohammed@elgwailykamal.com`,
`mohammed@granadafunds.com`) and already has its API key saved. You do not need the key.

## Rules

- Only send email to the owner's own addresses: `mohammedk@gmail.com` and `contact@granadafunds.com`.
- Never type, read out, copy or change the API key or backend URL in the add-in's Settings, and never
  print secrets in chat. If a screen asks for a key, ask the owner to paste it themselves.
- The owner signs in to Microsoft, Google, GitHub and Cloudflare themselves, in windows they can see.
  Never ask for passwords or codes in chat.
- The owner is **not yet using the live system for real emails**, so you may deploy to it without
  asking each time, provided that: the unit tests pass before the deploy, `e2e/t3_smoke.js` passes
  after it, and you fix or roll back at once if it doesn't. Tell the owner afterwards what changed.
  If the owner says they have started using it for real, go back to asking before every deploy.
- Never run a database migration without first exporting the database (see "Deploying").
- Never commit `secrets.local.txt`, `backup-*.sql` or anything containing keys (they are in `.gitignore`).
- Only one session should develop and deploy at a time. The cloud session that wrote this note has
  stopped; if the owner goes back to it, pull its commits before continuing here.

## One-time setup on the Mac (for development; not needed just to test)

1. **Node.js** 20 or newer (`node -v`). If missing, help the owner install the LTS version from nodejs.org.
2. **Dependencies**: `npm ci` in `backend/` and in `addin/` (both have an `.npmrc` with `legacy-peer-deps=true`; keep it).
3. **GitHub**: check `git push --dry-run`. If it is refused, the owner signs in (GitHub Desktop, or
   `gh auth login` if the GitHub CLI is installed). The repository is public, so cloning needs no sign-in.
4. **Cloudflare**: `cd backend && npx wrangler whoami`. If not logged in, run `npx wrangler login`;
   the owner approves in their browser. Account ID `71e710fcb993f5fd4f814bf123fe7980` is already in the config.
5. **Owner API key for smoke tests**: the owner has a file `secrets.local.txt` (lines `API_KEY=…` and
   `LINK_SIGNING_SECRET=…`). Ask them to put a copy in the repository root. Read values from it with
   shell commands; never display them.

## Development workflow

| Step | Command |
|---|---|
| Backend unit tests (48, run in the Workers runtime) | `cd backend && npm test && npm run typecheck` |
| Add-in unit tests (32) | `cd addin && npm test && npm run typecheck` |
| Browser tests with a simulated Outlook (51 checks) | `bash e2e/run-local.sh` (details in `e2e/README.md`) |
| Smoke test against the live site, under a temporary account | `E2E_API=… E2E_ADDIN=… E2E_KEY=$(sed -n 's/^API_KEY=//p' secrets.local.txt) node e2e/t3_smoke.js` |

### Deploying

- **Add-in** (static files): `cd addin && npm run deploy`. This builds with the live URLs and uploads.
  The manifest only needs re-installing in Outlook if `addin/manifest.xml` changed. Outlook caches the
  add-in's code: fully quit and reopen Outlook (Mac and iPhone) after a deploy.
- **Backend**: `cd backend && npx wrangler deploy`.
- **Database changes**: add a new numbered file in `backend/migrations/` (never edit one that has been
  applied; 0001–0005 are applied). Before applying to the live database, export it:
  `npx wrangler d1 export outlook-tracker --remote --output ../backup-<date>.sql`, test the migration
  on a local database with old-format rows, then `npm run db:migrate:remote`, then deploy the backend.
- After any deploy, run `e2e/t3_smoke.js` and fix or roll back before doing anything else.

### Useful things to know

- The add-in reports what its event handlers did to the backend (`POST /diag`, kept 7 days). Read them with
  `npx wrangler d1 execute outlook-tracker --remote --command "SELECT datetime(created_at/1000,'unixepoch') t, body FROM diag ORDER BY id DESC LIMIT 20"`.
  The task pane and the dashboard report the errors they show the same way (`handler: "pane-error"`,
  with `where`, the error, the last steps and what the Outlook client offers). To see only those, add
  `WHERE body LIKE '%pane-error%'`. Reports never contain subjects, recipients or message bodies.
- Classic Outlook on Windows loads `launchevent.js` in a JavaScript-only runtime: keep that bundle free
  of DOM APIs and never let a tracking failure block sending (`event.completed({ allowEvent: true })` always).
- Outlook mobile can only set the signature, not edit the body; see README section 1.
- Things not yet confirmed in real Outlook are listed under "What to find out" below and in the pull
  request description. Update the PR description's testing checklist as you confirm or fix them.
- Commit small, descriptive commits and push to the branch. Do not merge the pull request or mark it
  ready for review unless the owner asks.

The work to do, in priority order, with its current status, is in [`docs/ROADMAP.md`](ROADMAP.md).
Keep that file up to date as you go: it is the owner's view of progress.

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

### Driving the iPhone from the Mac (worked on 2026-11-28)

With iPhone Mirroring open and the owner's permission (macOS asks for Screen Recording for Claude): take pictures of the mirroring window with
`screencapture -R<x,y,w,h>` (window position from System Events), and tap or type with `cliclick` run **through the
"Control your Mac" connector** (`do shell script "/opt/homebrew/bin/cliclick c:X,Y"`), which has Accessibility; `cliclick` from the
session's own shell does not, and System Events `click at` does not reach the phone. The mobile handlers' reports in `diag`
(`platform: iOS`) are the evidence; the mirrored screen only confirms what the user would see.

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

## Recording what you find

Write findings to `docs/real-outlook-findings.md` (what you did, what you saw, exact error text,
console output). Commit it with the fix it led to, so the history explains why the code changed.
Tell the owner in plain words what was wrong, what you changed, and what they should re-check.
