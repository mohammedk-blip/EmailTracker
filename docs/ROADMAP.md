# Roadmap and status

Maintained by whichever session is doing the development. Update the Status column and the notes as
work is done, and commit the change with the work. Statuses: `todo`, `in progress`, `done` (with date),
`blocked` (say on what).

"Done" for any item means all of: unit tests pass, the simulated-Outlook tests in `e2e/` pass, it has
been seen working in **real Outlook** (say which client), and the pull request's testing checklist is updated.

## A. Confirm or fix in real Outlook (do these first, in order)

| # | Item | What is known | Status |
|---|---|---|---|
| A1 | **Send individually** produces sendable drafts | In Outlook on the web the copies were prepared (backend registered both) but no draft was ever sent. Unknown whether `displayNewMessageFormAsync` opened nothing, was blocked as a pop-up, or returned an error. Check signature handling (once / twice / missing) and that each draft carries exactly one pixel. | todo |
| A2 | **Notifications can be turned on** (Mac Chrome, then iPhone Home Screen app) | After a test run no push subscription existed on the backend for either device. Unknown error. Code: `addin/src/shared/push.ts`, `addin/src/dashboard/sw.js`, backend `/push/*`. | todo |
| A3 | **Alerts arrive end to end** | Needs A2. Backend recorded the first human open correctly but had no device to send to. Check open alert, click alert, and "Send a test alert". Delivery to real push services has never been exercised (only the encryption is verified against the RFC test vector). | todo |
| A4 | **"This email" tab** shows the open email's status | Simulated only. Check in Sent Items (web and Mac), with the pane pinned, and on a received email ("This email isn't tracked."). | todo |
| A5 | **Link click from another network** is recorded and alerts | Clicks from the owner's own devices are ignored on purpose, so this needs a device on another network (phone on mobile data). | todo |
| A6 | **iPhone "All accounts" inbox**: tracking starts on From switch or first recipient | Fixed in code and simulated; not confirmed on the phone. | todo |
| A7 | **Never-track on mobile** removes the pixel when a blocked recipient is added | Confirmed on the web on-send path; mobile path simulated only. | todo |
| A8 | **Manifest validation**: `cd addin && npm run validate` | Could not be run from the cloud build environment. | todo |
| A9 | **Daily digest** is delivered at the chosen hour | Needs A2. Logic is unit-tested; never delivered to a device. | todo |

## B. Improvements already agreed

| # | Item | Notes | Status |
|---|---|---|---|
| B1 | **Task pane reports its own errors** to the backend (`POST /diag`) | So failures like A1 and A2 can be read from the tracker instead of from screenshots. Use the existing `sendDiagnostics`; respect the per-mailbox diagnostics switch. Do this first: it makes everything in section A easier. | todo |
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
