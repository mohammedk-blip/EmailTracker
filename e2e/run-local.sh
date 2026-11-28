#!/bin/bash
# Runs the whole local end-to-end suite from a clean state: fresh local database, local build of the
# add-in, both servers, sample data, then t1 and t2. Stops the servers at the end.
#   bash e2e/run-local.sh        (needs Node, python3 and Playwright with Chromium: see README.md here)
set -u
cd "$(dirname "$0")/.."
ROOT=$(pwd)
[ -f backend/.dev.vars ] || printf 'API_KEY=local-owner-key-0000000000000000\nLINK_SIGNING_SECRET=local-link-secret\nALLOWED_ORIGINS=http://localhost:3000\nSENDER_MATCH=off\nMS_CLIENT_ID=\n' > backend/.dev.vars
# The local suite expects Microsoft sign-in to be off (the live ID in wrangler.jsonc must not leak in).
grep -q '^MS_CLIENT_ID=' backend/.dev.vars || printf 'MS_CLIENT_ID=\n' >> backend/.dev.vars
free() { lsof -ti "tcp:$1" -sTCP:LISTEN 2>/dev/null | xargs kill 2>/dev/null; }
free 8787; free 3000
trap 'free 8787; free 3000' EXIT
(cd backend && rm -rf .wrangler/state && npx wrangler d1 migrations apply outlook-tracker --local >/dev/null 2>&1 && exec npx wrangler dev --port 8787 >"$ROOT/e2e/backend.log" 2>&1) &
(cd addin && TRACKER_API_URL=http://localhost:8787 ADDIN_PUBLIC_URL=http://localhost:3000/ npx webpack --mode production >/dev/null 2>&1) || { echo "add-in build failed"; exit 1; }
(cd addin && exec python3 -m http.server 3000 -d dist >/dev/null 2>&1) &
for _ in $(seq 1 60); do
  curl -sf http://localhost:8787/health >/dev/null && curl -sf -o /dev/null http://localhost:3000/taskpane.html && break
  sleep 1
done
cd e2e && bash seed.sh >/dev/null
node t1_dashboard.js; a=$?
node t2_outlook.js; b=$?
[ "$a" -eq 0 ] && [ "$b" -eq 0 ]
