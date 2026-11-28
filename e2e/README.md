# End-to-end tests (local)

These drive the built add-in in a headless browser against a **local** backend. Outlook itself is
simulated with a fake `office.js`, so they prove the add-in's own logic and screens, not Outlook's behaviour.

The quick way, from the repository root, is `bash e2e/run-local.sh`: it does everything below from a clean
state (fresh local database, local build, both servers, sample data, `t1` then `t2`) and stops the servers.
Playwright is not a dependency of the repository: install it once with
`cd e2e && npm install --no-save --no-package-lock playwright && npx playwright install chromium`.

The same steps by hand:

```bash
# 1. Local backend (fresh local D1). backend/.dev.vars must contain:
#    API_KEY=local-owner-key-0000000000000000
#    LINK_SIGNING_SECRET=local-link-secret
#    ALLOWED_ORIGINS=http://localhost:3000
#    SENDER_MATCH=off
cd backend && rm -rf .wrangler/state && npx wrangler d1 migrations apply outlook-tracker --local && npx wrangler dev --port 8787 &

# 2. Local build of the add-in, served on port 3000
cd addin && TRACKER_API_URL=http://localhost:8787 ADDIN_PUBLIC_URL=http://localhost:3000/ npx webpack --mode production
python3 -m http.server 3000 -d dist &

# 3. Seed sample data, then run (needs Playwright with Chromium)
cd e2e && bash seed.sh && node t1_dashboard.js && node t2_outlook.js
```

`t1_dashboard.js`: lists, confidence labels, deal filter, deal ranking, digest, account settings,
team (per-user keys and isolation), notification deep links.
`t2_outlook.js`: compose pane (tag, link switch), individual sends (prepare, open one, open all), pane errors reported to `/diag`, on-send (normal, individual copy,
never-track), read-status pane incl. pinned-pane item changes, mobile handlers with the never-track list.

Run `t1` before `t2` on a fresh seed: `t2` adds emails, which changes the counts `t1` checks.
