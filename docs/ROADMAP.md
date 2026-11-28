# Roadmap and status

Maintained by whichever session is doing the development. Update the Status column and the notes as
work is done, and commit the change with the work. Statuses: `todo`, `in progress`, `done` (with date),
`blocked` (say on what).

"Done" for any item means all of: unit tests pass, the simulated-Outlook tests in `e2e/` pass, it has
been seen working in **real Outlook** (say which client), and the pull request's testing checklist is updated.

## A. Confirm or fix in real Outlook (do these first, in order)

| # | Item | What is known | Status |
|---|---|---|---|
| A1 | **Send individually** produces sendable drafts | **Fixed and confirmed 2026-11-28 in Outlook on the web (Chrome, `mohammed@elgwailykamal.com`).** Cause: `displayNewMessageForm*` only exist in read mode, so **Open draft** in the compose pane threw `displayNewMessageForm is not a function`. Now: **Prepare** while composing (copies kept in the browser, `pendingCopies.ts`), then an **Individual copies** card offers **Open draft** / **Open all** once any email is being read. Seen: each click creates a draft to one recipient with the body intact, the signature exactly once (Outlook adds its own; ours is left out), exactly one pixel; both sent with no "taking longer" dialog; tracker shows both as `individual`, `sent`, same group; the pane shows each with an Individual badge. Remaining: Outlook on Mac and Windows not tried; **Open all** with two or more still unopened not tried (one remaining worked); in a browser that blocks Outlook's pop-up the tick still appears, and repeated clicks end in "An internal error has occurred". Each such click still **creates a draft** in the mailbox (six identical "Local test individual 06:23" drafts were left in Drafts by repeated clicks where the pop-up was blocked), so "Open again" can pile up duplicates; worth telling the user the draft is in Drafts, or guarding against repeat clicks. Watch out: after a copy is sent, Outlook shows the original multi-recipient draft again with Send under the cursor. | done 2026-11-28 (web) |
| A2 | **Notifications can be turned on** (Mac Chrome, then iPhone Home Screen app) | 2026-11-28: works in the owner's everyday Chrome on the Mac (the owner turned it on: permission granted, service worker active, subscription saved; Settings shows "On for: Mac · Chrome"). It cannot work in the Claude app's built-in browser, where permission is "denied" before asking; the earlier failed attempts were most likely made somewhere like that, or in the Outlook pane. Each step of turning on is now traced and failures are reported (B1). iPhone Home Screen app not tried. | done 2026-11-28 (Mac Chrome); iPhone todo |
| A3 | **Alerts arrive end to end** | 2026-11-28, Mac Chrome: test alert banner seen by the owner once Google Chrome was allowed in macOS System Settings → Notifications (before that the push reached Chrome but macOS showed nothing). Open alert: a fresh email to Gmail sent 06:57:20 was opened by the owner and logged at 06:58:50 as human / medium (GoogleImageProxy); the push to "Mac · Chrome" was accepted in the same second. The owner saw the banner. An earlier copy the owner opened showed only Gmail's scan 6 s after sending and no later request (cause not established: possibly opened elsewhere or images not loaded). Click alert: see A5. Still to see: alerts on the iPhone itself. | done on Mac Chrome 2026-11-28; iPhone todo |
| A4 | **"This email" tab** shows the open email's status | 2026-11-28, Outlook on the web: works for a sent email (subject, recipient, sent time, status badge, opens with confidence), for a received email ("This email isn't tracked. …"), and with the pane pinned it follows the selected email. Still to check: Outlook on Mac. Cosmetic: long lines break mid-word in the narrow pane. | done 2026-11-28 (web); Mac todo |
| A5 | **Link click from another network** is recorded and alerts | 2026-11-28: the owner tapped the tracked signature link in the Gmail app on an iPhone on mobile data. Logged at 07:02:56 as a human click, high confidence (AT&T, US, iPhone); email status became Clicked; the push to "Mac · Chrome" was accepted in the same second. Owner to confirm the banner and that the booking page opened. | done 2026-11-28 |
| A6 | **iPhone "All accounts" inbox**: tracking starts on From switch or first recipient | 2026-11-28, Outlook iOS 16.112, All Accounts inbox, From switched to `mohammed@granadafunds.com`: `onMessageFromChanged` → "started tracking <id> with the new From account's signature" (saved signature for that address, 2638 chars, 464 ms); `onMessageRecipientsChanged` 8 s later → "updated <id>"; the email is listed as `mobile-compose`, sent, to the right recipient and sender. Gap seen: the **subject is blank** on the tracker, because the owner typed it after adding the recipient and nothing fires on mobile after that (no on-send there). | done 2026-11-28; blank-subject gap noted |
| A7 | **Never-track on mobile** removes the pixel when a blocked recipient is added | 2026-11-28, Outlook iOS (driven through iPhone Mirroring), From `mohammed@granadafunds.com`, with `example.com` temporarily on the never-track list: From switch → "started tracking <id>"; first recipient → "updated <id>"; adding `test@example.com` → `onMessageRecipientsChanged`: "tracking removed (never-track list)"; the tracker no longer lists the draft; the visible signature stayed. Draft discarded, test entry removed. Not checked: the signature HTML itself (the pixel is invisible), and removing the blocked recipient again. | done 2026-11-28 |
| A8 | **Manifest validation**: `cd addin && npm run validate` | 2026-11-28, from the owner's Mac: "The manifest is valid." (Microsoft's validation service; `addin/manifest.xml`, the localhost one the deployed manifest is generated from). | done 2026-11-28 |
| A9 | **Daily digest** is delivered at the chosen hour | Needs A2. Logic is unit-tested; never delivered to a device. | todo |

## B. Improvements already agreed

| # | Item | Notes | Status |
|---|---|---|---|
| B1 | **Task pane reports its own errors** to the backend (`POST /diag`) | `addin/src/shared/report.ts`: every error shown in the pane or dashboard is posted as `handler: "pane-error"` with where it failed, the error, the last 25 steps and what the client offers (requirement sets, which `displayNewMessageForm*` functions exist, notification permission, framed or not). No subjects, recipients or bodies. Honours the per-mailbox diagnostics switch; the same error is not repeated within a minute and a page sends at most 25. Uncaught errors and rejected promises are reported too. Seen working in Outlook on the web: the A1 failure arrived in `diag` with `openCompose: async=undefined sync=undefined`. The dashboard has no diagnostics switch of its own (it reports unless B3 turns the default off). | done 2026-11-28 |
| B2 | **Custom tracking domain** | Code is built (`TRACKING_ORIGINS`, README section 4). Needs the owner: a domain whose DNS is on Cloudflare, then a custom domain on the Worker. Ask the owner which domain. | blocked on owner |
| B4 | **Hint when a test alert shows no banner** | After "Test sent to N device(s)" the dashboard now says to allow the browser's notifications in the computer's or phone's own settings and to check Focus / Do Not Disturb. Came from A3. | done 2026-11-28 |
| B5 | **No accidental duplicate drafts** in Send individually | Outlook creates a draft on every request, even when its window is blocked. "Open again" now asks first ("look in your Drafts folder first") and needs a second click on "Make another draft"; the card also says where the draft is if no window appears. Came from A1. | done 2026-11-28 |
| B6 | **Redesigned pane and dashboard** (asked for by the owner 2026-11-28) | Elgwaily Kamal brand identity v2.0 applied (`addin/src/taskpane/theme.ts`): navy `#16324F` anchor, Cormorant Garamond headings, Inter text, light grey panels, dark palette inside dark Outlook. Emails are separate cards; Sent / Read / Clicked figures head the Emails and Digest tabs; every status, confidence label, tier, score, counter, tab and switch explains itself in a tooltip on hover, keyboard focus or tap (`components/ui.tsx`). Wording unchanged where tests and users rely on it. No logo is shown: the brand guide reserves the marks for firm materials and this tool is also used from the Granada mailbox, so ask the brand owner before adding one. Checked 2026-11-28 with the owner's real data on the live dashboard (desktop, phone width, dark) and in the pane in Outlook on the web (Granada mailbox, a sent email): brand fonts load, cards, figures and tooltips show. Three fixes from that check: the dashboard now follows the device's light/dark setting (the pane still follows Outlook's own theme, and stays light where Outlook does not report one, as in Outlook on the web); the tabs wrap onto a second row in a narrow pane instead of hiding Settings; "1 emails" and "open(s)" wording. Not yet seen: Outlook for Mac/Windows, iPhone, and the dark palette inside Outlook. | done 2026-11-28 (web confirmed) |
| B3 | **Turn diagnostics off by default** once section A is done | It is on by default while testing (7-day retention). | todo |

## C. Decisions to ask the owner about before building

- **Signature links and link tracking.** With link tracking on, links inside the signature (for example
  "Book time to meet with me") are rewritten too. Option: leave links inside the signature block alone.
- **Sender detection.** Default is "same IP, or same user agent on the same network". The owner can
  choose stricter or looser (`SENDER_MATCH`, README section 2).

## D. Ideas discussed but not started (ask the owner before starting any)

Follow-up nudges; reply detection; CSV/Excel export per deal; sync to a CRM (Airtable or Decile Hub);
link labels ("Clicked: Data room"); hosted documents with view tracking; "which company opened" view
from the network owner; excluding internal recipients; search and filters on the dashboard; a screen
to manage the per-account mobile signatures; a privacy-notice footer option; purging a deal's data
when it closes; email delivery of alerts and digests (needs a domain on Cloudflare).

## Done (built, unit-tested, simulated, and deployed)

Confidence labels and "Possibly opened"; Gmail opens as human/medium; deal tags and engagement ranking;
per-email link switch; never-track list (web on-send confirmed in real Outlook); individual-send
backend; alerts and digest backend; per-user accounts and Team screen; read-status tab; installable
dashboard; per-address mobile signatures; on-send tracking on web and Mac and mobile signature tracking
on iOS (both confirmed in real Outlook).
