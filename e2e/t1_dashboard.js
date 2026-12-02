const { chromium, A, B, KEY, check, api, open, SETTINGS, summary } = require('./lib');
const fs = require('fs');
(async () => {
  const browser = await chromium.launch();
  // ---- S1: dashboard as owner
  let { page, errors } = await open(browser, `${A}/dashboard.html`, 'none', { localStorage: { apiUrl: B, apiKey: KEY } }, { viewport: { width: 430, height: 1100 } });
  await page.getByText('Project Falcon teaser - Buyer A').first().waitFor({ timeout: 15000 });
  const text2 = async (p) => (await p.locator('body').innerText()).replace(/\s+/g, ' ');
  const text = async () => (await page.locator('body').innerText()).replace(/\s+/g, ' ');
  let t = await text();
  check('Emails tab lists the 6 visible emails', ['Buyer A', 'Buyer B', 'Buyer C', 'two people', 'Untagged intro', 'Old email nobody opened'].every((s) => t.includes(s)), t.slice(0, 300));
  check('status labels: Clicked / Opened (medium) / Possibly opened / Automated only / Not opened',
    ['Clicked', 'Opened (medium confidence)', 'Possibly opened', 'Automated only', 'Not opened'].every((s) => t.includes(s)), t.slice(0, 600));
  check('no "This email" tab outside Outlook', !(await page.getByRole('tab', { name: 'This email' }).count()));
  await page.getByText('Project Falcon teaser - Buyer B').first().click();
  await page.getByText('Opened in Gmail').first().waitFor({ timeout: 5000 });
  t = await text();
  check('event shows confidence label and reason', t.includes('Human · medium confidence') && t.includes('Opened in Gmail (Google hides'), '');
  // Every label explains itself on hover or keyboard focus
  await page.getByText('Not opened', { exact: true }).first().hover();
  await page.getByText(/does not prove it is unread/).waitFor({ timeout: 5000 });
  await page.getByText('Automated only', { exact: true }).first().focus();
  await page.getByText(/Only scanners or mail servers have loaded this email/).waitFor({ timeout: 5000 });
  check('labels explain themselves in a tooltip (hover and keyboard focus)', true);
  await page.mouse.move(0, 0); await page.keyboard.press('Escape');
  await page.screenshot({ path: 'dash-emails.png', fullPage: true });

  // filter by deal
  await page.getByRole('combobox', { name: 'Filter by deal' }).click();
  await page.getByRole('option', { name: 'Project Falcon' }).click();
  await page.waitForTimeout(800);
  t = await text();
  check('deal filter hides untagged emails', !t.includes('Untagged intro') && t.includes('Buyer A'));

  // Deals
  await page.getByRole('tab', { name: 'Deals' }).click();
  await page.getByRole('button', { name: /Project Falcon/ }).click();
  await page.getByText('Recipients by engagement').waitFor({ timeout: 8000 });
  await page.waitForTimeout(500);
  t = await text();
  const order = ['a@buyer-a.com', 'b@buyer-b.com', 'd@buyer-d.com', 'c@buyer-c.com'].map((e) => t.indexOf(e));
  check('deal view ranks recipients (A hot first, then B, shared D/E, C)', order.every((x) => x > 0) && order[0] < order[1] && order[1] < order[2] && order[2] < order[3], order.join(','));
  check('tiers and shared note shown', t.includes('Hot') && t.includes('Warm') && t.includes('Cold') && t.includes('Shared: some emails went to several people'));
  check('deal totals', t.includes('4 emails · 3 opened · 1 clicked'), t.slice(0, 200));
  await page.screenshot({ path: 'dash-deal.png', fullPage: true });

  // Digest
  await page.getByRole('tab', { name: 'Digest' }).click();
  await page.getByText('Never opened').first().waitFor({ timeout: 8000 });
  t = await text();
  check('digest (24h) counts', /5\s*sent\s*3\s*read\s*1\s*follow up/i.test(t) && /Clicked a link \(1\)/.test(t), t.slice(0, 300));
  check('digest lists stale email under follow-up', t.indexOf('Old email nobody opened') > t.indexOf('Never opened ('));
  check('digest has the read-then-quiet section', /Read, then quiet \(\d+\)/.test(t), t.slice(0, 300));
  await page.screenshot({ path: 'dash-digest.png', fullPage: true });

  // Settings: account
  await page.getByRole('tab', { name: 'Settings' }).click();
  await page.getByRole('button', { name: /Never-track list/ }).click();
  await page.getByLabel('Never track').fill('counsel@lawfirm.com\nregulator.gov\nnot valid');
  await page.getByLabel('Your name').fill('Mohammed');
  await page.getByRole('button', { name: 'Save account settings' }).click();
  await page.getByText('Account settings saved.').waitFor({ timeout: 8000 });
  const me = api('/me');
  check('never-track list saved and sanitised on the server', JSON.stringify(me.settings.neverTrack) === '["counsel@lawfirm.com","regulator.gov"]' && me.name === 'Mohammed', JSON.stringify(me.settings.neverTrack));

  // Settings: push section + test alert with nothing configured
  t = await text();
  check('notification section rendered', t.includes('Notifications on this device'));
  await page.getByRole('button', { name: 'Send a test alert' }).click();
  await page.getByText('Nothing to send to').waitFor({ timeout: 8000 });
  check('test alert explains when no device is subscribed', true);
  const sw = await page.evaluate(async () => { try { const r = await navigator.serviceWorker.register('sw.js'); await navigator.serviceWorker.ready; return !!r; } catch (e) { return String(e); } });
  check('service worker registers', sw === true, String(sw));

  // Settings: team
  await page.getByRole('button', { name: 'Team' }).click();
  await page.getByText('Analyst Amy').first().waitFor({ timeout: 8000 });
  await page.getByPlaceholder('Name').fill('Partner Pat');
  await page.getByRole('button', { name: 'Add person' }).click();
  await page.getByText(/API key for Partner Pat/).waitFor({ timeout: 8000 });
  const keyShown = (await page.locator('code').first().innerText()).trim();
  check('new team member key is shown once and works', /^etk_[0-9a-f]{64}$/.test(keyShown) && api('/me', 'GET', undefined, keyShown).name === 'Partner Pat', keyShown.slice(0, 12));
  await page.screenshot({ path: 'dash-settings.png', fullPage: true });
  check('dashboard: no page errors', errors.length === 0, errors.join(' | '));
  await page.context().close();

  // ---- S2: member sees only their own data and no Team section
  const mk = fs.readFileSync('member.key', 'utf8').trim();
  ({ page, errors } = await open(browser, `${A}/dashboard.html`, 'none', { localStorage: { apiUrl: B, apiKey: mk } }));
  await page.getByText('Amy own email').first().waitFor({ timeout: 15000 });
  t = (await page.locator('body').innerText());
  check('member sees only their own email', !t.includes('Buyer A') && t.includes('Amy own email'));
  await page.getByRole('tab', { name: 'Settings' }).click();
  await page.getByRole('button', { name: /Connection/ }).waitFor();
  check('member has no Team section', !(await page.getByRole('button', { name: 'Team' }).count()));
  check('member dashboard: no page errors', errors.length === 0, errors.join(' | '));

  // Sign in with Microsoft: hidden until the tracker has it set up, then it replaces the key fields
  await page.getByRole('button', { name: /Connection/ }).click();
  await page.getByLabel('API key').waitFor({ timeout: 5000 });
  check('no Microsoft button when sign-in is not set up; key fields shown', !(await page.getByRole('button', { name: /Microsoft/ }).count()));
  ({ page, errors } = await open(browser, `${A}/dashboard.html`, 'none', { localStorage: { apiUrl: B, apiKey: '' } }));
  await page.route('**/auth/config', (r) => r.fulfill({ status: 200, contentType: 'application/json', headers: { 'Access-Control-Allow-Origin': '*' }, body: JSON.stringify({ microsoft: { clientId: '11111111-2222-4333-8444-555555555555' } }) }));
  await page.reload();
  await page.getByRole('tab', { name: 'Settings' }).click();
  await page.getByRole('button', { name: 'Sign in with Microsoft' }).waitFor({ timeout: 15000 });
  check('new person sees "Sign in with Microsoft" and no key fields', !(await page.getByLabel('API key').count()));
  await page.getByRole('button', { name: 'Use a key instead' }).click();
  await page.getByLabel('API key').waitFor({ timeout: 5000 });
  check('"Use a key instead" brings the key fields back', true);
  const bridge = await page.request.get(`${A}/auth-redirect.html`);
  const bridgeHtml = await bridge.text();
  check('sign-in return page is built, titled "Signing in" and loads its script', bridge.ok() && bridgeHtml.includes('<title>Signing in</title>') && /authRedirect/.test(bridgeHtml), bridgeHtml.slice(0, 200));
  await page.screenshot({ path: 'dash-signin.png', fullPage: true });

  // notification deep link
  ({ page } = await open(browser, `${A}/dashboard.html#m=seedmsgA000000000001`, 'none', { localStorage: { apiUrl: B, apiKey: KEY } }));
  await page.getByText('Show all emails').waitFor({ timeout: 15000 });
  await page.getByText('example.com/dataroom').first().waitFor({ timeout: 15000 });
  t = await page.locator('body').innerText();
  check('notification link opens just that email, expanded', t.includes('Buyer A') && !t.includes('Buyer B') && t.includes('example.com/dataroom'));

  // ---- new: first-run welcome, team activity, ticking a follow-up off
  ({ page } = await open(browser, `${A}/dashboard.html`, 'none', { localStorage: { apiUrl: B, apiKey: '' } }, { viewport: { width: 430, height: 1100 } }));
  await page.getByTestId('welcome').waitFor({ timeout: 15000 });
  t = await text2(page);
  check('signed out: welcome explains the steps and what is recorded', t.includes('Welcome to Email Tracker') && t.includes('What is recorded') && t.includes('Never the text of the email') && !t.includes('Got it'), t.slice(0, 300));
  await page.screenshot({ path: 'dash-welcome.png', fullPage: true });

  ({ page } = await open(browser, `${A}/dashboard.html`, 'none', { localStorage: { apiUrl: B, apiKey: KEY } }, { viewport: { width: 430, height: 1100 } }));
  await page.getByTestId('welcome').waitFor({ timeout: 15000 });
  check('signed in, first time: "You\'re set up" card with Got it', (await text2(page)).includes("You're set up"));
  await page.getByRole('button', { name: 'Got it' }).click();
  await page.waitForTimeout(300);
  check('Got it removes the card and is remembered', !(await page.getByTestId('welcome').count()) && (await page.evaluate(() => JSON.parse(localStorage.getItem('trackerSettings')).welcomed)) === true);

  await page.getByRole('tab', { name: 'Settings' }).click();
  await page.getByRole('button', { name: 'Team' }).click();
  await page.getByTestId('team-activity').getByText(/sent ·/).first().waitFor({ timeout: 8000 });
  t = await page.getByTestId('team-activity').innerText();
  check('team activity shows totals per person and no subjects or recipients', /Team activity/.test(t) && /\d+ sent · \d+ read/.test(t) && /Using it/i.test(t) && !/buyer|Falcon/i.test(t), t.slice(0, 300));
  await page.waitForTimeout(600);
  await page.screenshot({ path: 'dash-team.png', fullPage: true });

  await page.getByRole('tab', { name: 'Digest' }).click();
  await page.getByText('Old email nobody opened').first().click();
  await page.getByRole('button', { name: 'Done: stop suggesting this' }).click();
  await page.getByText('Never opened (0)').waitFor({ timeout: 8000 });
  check('Done takes an email off the follow-up list', !(await text2(page)).includes('Old email nobody opened'));
  await api('/messages/' + (await api('/messages?limit=100')).messages.find((m) => m.subject === 'Old email nobody opened').id, 'PATCH', { followUpDone: false });
  await browser.close();
  process.exit(summary() ? 1 : 0);
})().catch((e) => { console.error('CRASH', e); process.exit(2); });
