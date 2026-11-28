# Roadmap and status

Maintained by whichever session is doing the development. Update the Status column and the notes as
work is done, and commit the change with the work. Statuses: `todo`, `in progress`, `done` (with date),
`blocked` (say on what).

"Done" for any item means all of: unit tests pass, the simulated-Outlook tests in `e2e/` pass, it has
been seen working in **real Outlook** (say which client), and the pull request's testing checklist is updated.

## A. Confirm or fix in real Outlook (do these first, in order)

| # | Item | What is known | Status |
|---|---|---|---|
| A1 | **Send individually** produces sendable drafts | **Cause found 2026-11-28 (Outlook on the web):** in compose mode `Office.context.mailbox` has neither `displayNewMessageFormAsync` nor `displayNewMessageForm` (Microsoft lists both as "Applicable Outlook mode: Read"), so **Open draft** throws `displayNewMessageForm is not a function` and nothing opens. Not a pop-up blocker. The simulated Outlook offered the function in compose mode, which is why the tests passed. **Fix deployed 2026-11-28:** copies are prepared while composing and kept in the browser (`pendingCopies.ts`, on the device only, for at most a week); an "Individual copies" card in the pane offers the Open buttons once any email is being read. Seen in Outlook on the web: the card appears in read mode with the saved copies, and **Open draft** is accepted by Outlook, which then opens the draft as a pop-up window. Not yet seen: the draft itself (the automated browser blocks pop-ups it did not get from a human click), so still to check with the owner clicking: signature once / twice / missing, exactly one pixel per draft, sending, and Open all. Note: Outlook reports success even when the pop-up was blocked, so the tick only means "asked". | in progress |
| A2 | **Notifications can be turned on** (Mac Chrome, then iPhone Home Screen app) | After a test run no push subscription existed on the backend for either device. Unknown error. Code: `addin/src/shared/push.ts`, `addin/src/dashboard/sw.js`, backend `/push/*`. 2026-11-28: in the Claude app's built-in browser permission is "denied" before asking, so it fails with "Notifications were not allowed…" there; that browser cannot be used for this item. Not yet run in the owner's everyday Chrome. The steps of turning on are now recorded and reported (B1). | todo |
| A3 | **Alerts arrive end to end** | Needs A2. Backend recorded the first human open correctly but had no device to send to. Check open alert, click alert, and "Send a test alert". Delivery to real push services has never been exercised (only the encryption is verified against the RFC test vector). | todo |
| A4 | **"This email" tab** shows the open email's status | 2026-11-28, Outlook on the web: works for a sent email in Sent Items (subject, recipient, sent time, status badge, opens with confidence) and for a received email ("This email isn't tracked. …"). Still to check: with the pane pinned, and Outlook on Mac. Cosmetic: long lines break mid-word in the narrow pane. | in progress |
| A5 | **Link click from another network** is recorded and alerts | Clicks from the owner's own devices are ignored on purpose, so this needs a device on another network (phone on mobile data). | todo |
| A6 | **iPhone "All accounts" inbox**: tracking starts on From switch or first recipient | Fixed in code and simulated; not confirmed on the phone. | todo |
| A7 | **Never-track on mobile** removes the pixel when a blocked recipient is added | Confirmed on the web on-send path; mobile path simulated only. | todo |
| A8 | **Manifest validation**: `cd addin && npm run validate` | Could not be run from the cloud build environment. | todo |
| A9 | **Daily digest** is delivered at the chosen hour | Needs A2. Logic is unit-tested; never delivered to a device. | todo |

## B. Improvements already agreed

| # | Item | Notes | Status |
|---|---|---|---|
| B1 | **Task pane reports its own errors** to the backend (`POST /diag`) | `addin/src/shared/report.ts`: every error shown in the pane or dashboard is posted as `handler: "pane-error"` with where it failed, the error, the last 25 steps and what the client offers (requirement sets, which `displayNewMessageForm*` functions exist, notification permission, framed or not). No subjects, recipients or bodies. Honours the per-mailbox diagnostics switch; the same error is not repeated within a minute and a page sends at most 25. Uncaught errors and rejected promises are reported too. Seen working in Outlook on the web: the A1 failure arrived in `diag` with `openCompose: async=undefined sync=undefined`. The dashboard has no diagnostics switch of its own (it reports unless B3 turns the default off). | done 2026-11-28 |
| B2 | **Custom tracking domain** | Code is built (`TRACKING_ORIGINS`, README section 4). Needs the owner: a domain whose DNS is on Cloudflare, then a custom domain on the Worker. Ask the owner which domain. | blocked on owner |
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
