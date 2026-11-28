// Smoke test for a DEPLOYED backend + add-in. Everything runs under a temporary member
// account that is deleted at the end, so the owner's data is not touched.
//   E2E_API=https://<worker> E2E_ADDIN=https://<addin host> E2E_KEY=<owner key> [E2E_PROXY=...] node t3_smoke.js
const { launch, A, B, check, api, open, runHandler, SETTINGS, summary } = require('./lib');
const pixelIds = (html) => [...html.matchAll(/\/o\/([A-Za-z0-9_-]+)\.gif/g)].map((m) => m[1]);
const { execSync } = require('child_process');
const UA_H = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0 Safari/537.36';
(async () => {
  const before = api('/messages?limit=200').messages.length;
  const created = api('/users', 'POST', { name: 'ZZ smoke test (temporary)' });
  const key = created.apiKey, uid = created.user.id;
  check('temporary account created', /^etk_/.test(key || ''));
  let browser;
  try {
    const me = api('/me', 'GET', undefined, key);
    check('member account signs in', me.role === 'member');
    api('/me', 'PATCH', { settings: { neverTrack: ['never.example'] } }, key);
    const reg = api('/messages', 'POST', { id: 'smoke' + Date.now() + 'abcdef', subject: 'Smoke', recipients: ['a@smoke.example'], tag: 'Smoke Deal', sentAt: Date.now() - 3600000, links: ['https://example.com/x'] }, key);
    check('register returns pixel + signed link', reg.tracked === true && /\/o\/smoke/.test(reg.pixelUrl) && Object.keys(reg.trackedLinks).length === 1);
    check('pixel endpoint serves a GIF', execSync(`curl -s -o /dev/null -w '%{http_code} %{content_type}' -A '${UA_H}' '${reg.pixelUrl}'`).toString() === '200 image/gif');
    check('tracked link redirects', execSync(`curl -s -o /dev/null -w '%{http_code} %{redirect_url}' -A '${UA_H}' '${reg.trackedLinks['https://example.com/x']}'`).toString().startsWith('302 https://example.com/x'));
    await new Promise((r) => setTimeout(r, 2500));
    const m = api(`/messages/${reg.id}`, 'GET', undefined, key);
    const seen = m.opens.length + m.summary.ignoredSenderOpens;
    check('open was processed (logged, or ignored as same-IP sender)', seen >= 1, JSON.stringify(m.summary));
    check('never-track refuses', api('/messages', 'POST', { id: 'smokenever' + Date.now() + 'ab', recipients: ['x@never.example'] }, key).tracked === false);
    check('deals + digest + push key respond', api('/deals', 'GET', undefined, key).deals[0].tag === 'Smoke Deal' && api('/digest', 'GET', undefined, key).sent >= 1 && /^B/.test(api('/push/key', 'GET', undefined, key).publicKey));
    check('member cannot list users', api('/users', 'GET', undefined, key).error === 'forbidden');

    browser = await launch();
    const S = { ...SETTINGS, apiUrl: B, apiKey: key, diagnostics: false };
    // on-send through the deployed launchevent.js
    let { page, errors } = await open(browser, `${A}/commands.html`, 'compose', { settings: S, to: ['buyer@smoke.example'], subject: 'Smoke on-send' });
    await page.waitForFunction(() => window.__h && window.__h.onMessageSendHandler, null, { timeout: 20000 });
    const t0 = Date.now();
    const r = await runHandler(page, 'onMessageSendHandler');
    const body = await page.evaluate(() => window.__body);
    const id = pixelIds(body)[0];
    check(`deployed on-send completes and inserts a pixel (${Date.now() - t0} ms)`, r.completed && r.opts.allowEvent === true && !!id && api(`/messages/${id}`, 'GET', undefined, key).subject === 'Smoke on-send');
    // individual drafts through the deployed task pane
    ({ page, errors } = await open(browser, `${A}/taskpane.html`, 'compose', { settings: S, to: ['p@smoke.example', 'q@smoke.example'], subject: 'Smoke split' }));
    await page.getByRole('button', { name: 'Create individual drafts…' }).click({ timeout: 20000 });
    await page.getByRole('button', { name: 'Prepare 2 drafts' }).click();
    await page.getByText(/2 tracked copies are saved and waiting/).waitFor({ timeout: 20000 });
    const saved = await page.evaluate(() => localStorage.getItem('trackerPendingCopies'));
    const composeErrors = errors;
    // prepared while composing, opened while reading (the only place Outlook allows it)
    ({ page, errors } = await open(browser, `${A}/taskpane.html`, 'read', { settings: S, storage: { trackerPendingCopies: saved } }));
    await page.getByRole('button', { name: 'Open all' }).click({ timeout: 20000 });
    await page.waitForFunction(() => window.__forms.length === 2, null, { timeout: 20000 });
    check('deployed task pane: individual drafts', (await page.evaluate(() => window.__forms.length)) === 2 && errors.length === 0 && composeErrors.length === 0, [...composeErrors, ...errors].join('|'));
    // read pane
    ({ page, errors } = await open(browser, `${A}/taskpane.html`, 'read', { settings: S, body: `<html><body><img src="${reg.pixelUrl}"></body></html>` }));
    await page.getByText('Smoke Deal').first().waitFor({ timeout: 20000 });
    check('deployed task pane: read status', errors.length === 0, errors.join('|'));
    // dashboard
    ({ page, errors } = await open(browser, `${A}/dashboard.html`, 'none', { localStorage: { apiUrl: B, apiKey: key } }));
    await page.getByText('Smoke on-send').first().waitFor({ timeout: 20000 });
    await page.getByRole('tab', { name: 'Deals' }).click();
    await page.getByRole('button', { name: /Smoke Deal/ }).waitFor({ timeout: 10000 });
    check('deployed dashboard: emails and deals', errors.length === 0, errors.join('|'));
  } catch (e) {
    check('smoke run crashed', false, String(e).slice(0, 300));
  } finally {
    if (browser) await browser.close();
    const del = api(`/users/${uid}`, 'DELETE');
    check('temporary account and its data deleted', del.ok === true && api('/me', 'GET', undefined, key).error === 'unauthorized');
    check('owner data untouched', api('/messages?limit=200').messages.length === before, `before ${before}`);
  }
  process.exit(summary() ? 1 : 0);
})();
