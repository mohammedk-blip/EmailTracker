const { chromium, A, B, KEY, check, api, open, runHandler, SETTINGS, summary } = require('./lib');
const pixelIds = (html) => [...html.matchAll(/localhost:8787\/o\/([A-Za-z0-9_-]+)\.gif/g)].map((m) => m[1]);
(async () => {
  const browser = await chromium.launch();
  const TO = ['x@buyer-x.com', 'y@buyer-y.com', 'z@regulator.gov'];

  // ---- S3: compose pane
  let { page, errors } = await open(browser, `${A}/taskpane.html`, 'compose', { settings: SETTINGS, to: TO, subject: 'Falcon teaser', body: '<html><body><p>Hello</p><a href="https://example.com/teaser">Teaser</a><div id="Signature"><p>MY-SIGNATURE</p></div></body></html>' });
  await page.getByText('Track this email when sent').waitFor({ timeout: 15000 });
  check('compose: "This email" tab is selected with the tracking switch', true);
  const tagBox = page.getByRole('combobox', { name: 'Deal / tag' });
  await tagBox.click();
  await page.getByRole('option', { name: 'Project Falcon' }).click();
  await page.getByText('Track link clicks in this email').click();
  await page.waitForTimeout(300);
  let sess = await page.evaluate(() => window.__session);
  check('tag and per-email link switch are stored on the draft', sess['tracker.tag'] === 'Project Falcon' && sess['tracker.links'] === '1', JSON.stringify(sess));

  // Individual sends (z@regulator.gov is on the never-track list)
  await page.getByRole('button', { name: 'Create individual drafts…' }).click();
  await page.getByText(/This prepares 3 separate drafts/).waitFor({ timeout: 8000 });
  await page.getByRole('button', { name: 'Prepare 3 drafts' }).click();
  await page.getByText(/2 tracked copies are saved and waiting/).waitFor({ timeout: 15000 });
  let note = await page.locator('body').innerText();
  check('individual (compose): copies are saved, nothing opens and no Open buttons are offered', (await page.evaluate(() => window.__forms.length)) === 0 && (await page.getByRole('button', { name: 'Open draft' }).count()) === 0 && /click any email in your mail list/.test(note), note.slice(0, 300));
  check('individual: never-track recipient is skipped and reported', note.includes('Skipped (never-track list): z@regulator.gov'));
  const PENDING = 'trackerPendingCopies';
  const saved = await page.evaluate((k) => localStorage.getItem(k), PENDING);
  await page.screenshot({ path: 'compose.png', fullPage: true });
  check('compose pane: no page errors', errors.length === 0, errors.join(' | '));
  await page.context().close();

  // The copies are opened from the pane once an email is being read (the only place Outlook allows it).
  ({ page, errors } = await open(browser, `${A}/taskpane.html`, 'read', { settings: SETTINGS, storage: { [PENDING]: saved } }));
  await page.getByText(/2 tracked copies are ready/).waitFor({ timeout: 15000 });
  check('individual (read): the saved copies are offered, nothing opens until asked', (await page.evaluate(() => window.__forms.length)) === 0);
  await page.getByRole('button', { name: 'Open draft' }).first().click();
  await page.waitForFunction(() => window.__forms.length === 1);
  check('individual: "Open draft" opens exactly one window', true);
  await page.getByRole('button', { name: 'Open all' }).click();
  await page.waitForFunction(() => window.__forms.length === 2, null, { timeout: 15000 });
  const forms = await page.evaluate(() => window.__forms);
  check('individual: one draft per trackable recipient', forms.length === 2 && forms[0].toRecipients[0] === 'x@buyer-x.com' && forms[1].toRecipients[0] === 'y@buyer-y.com' && forms[0].subject === 'Falcon teaser', JSON.stringify(forms.map((f) => f.toRecipients)));
  check('individual: signature block is left out of the copies, body kept', !forms[0].htmlBody.includes('MY-SIGNATURE') && forms[0].htmlBody.includes('Hello'), forms[0].htmlBody.slice(0, 300));
  const ids = forms.map((f) => pixelIds(f.htmlBody));
  check('individual: each draft has its own single pixel', ids[0].length === 1 && ids[1].length === 1 && ids[0][0] !== ids[1][0], JSON.stringify(ids));
  check('individual: links are tracked per recipient', forms[0].htmlBody.includes(`/l/${ids[0][0]}?u=`) && forms[1].htmlBody.includes(`/l/${ids[1][0]}?u=`));
  check('individual: copies stay hidden until sent', !api('/messages?limit=50').messages.some((m) => ids.flat().includes(m.id)));
  await page.getByRole('button', { name: 'Open again' }).first().waitFor({ timeout: 5000 });
  await page.getByRole('button', { name: 'Open again' }).first().click();
  await page.getByText(/already created: look in your Drafts folder first/).waitFor({ timeout: 5000 });
  const afterAsk = await page.evaluate(() => window.__forms.length);
  await page.getByRole('button', { name: 'Make another draft' }).click();
  await page.waitForFunction(() => window.__forms.length === 3, null, { timeout: 5000 });
  check('individual: "Open again" asks first, so repeated clicks do not pile up drafts', afterAsk === 2);
  await page.getByRole('button', { name: 'Finished: remove from here' }).click();
  await page.waitForFunction((k) => localStorage.getItem(k) === null, PENDING, { timeout: 5000 });
  check('individual: opened copies are ticked and a finished set can be removed', (await page.getByTestId('pending-copies').count()) === 0);
  check('individual (read) pane: no page errors', errors.length === 0, errors.join(' | '));
  await page.context().close();

  // ---- S3b: an error shown in the pane is also reported to the tracker (POST /diag), with no message content
  ({ page, errors } = await open(browser, `${A}/taskpane.html`, 'read', { settings: { ...SETTINGS, diagnostics: true }, failNewMessageForm: 'Simulated Outlook refusal', storage: { [PENDING]: saved } }));
  const diag = [];
  page.on('request', (r) => { if (r.method() === 'POST' && r.url().endsWith('/diag')) diag.push(r.postData() || ''); });
  await page.getByRole('button', { name: 'Open draft' }).first().click({ timeout: 15000 });
  await page.getByText(/Simulated Outlook refusal/).waitFor({ timeout: 8000 });
  await page.waitForTimeout(500);
  const rep = diag.map((d) => JSON.parse(d)).find((d) => d.handler === 'pane-error');
  check('pane error: shown next to the recipient and reported to the tracker with where it failed', !!rep && rep.where === 'individual.openDraft' && /Simulated Outlook refusal/.test(rep.error.message) && rep.client.surface === 'pane-read' && rep.client.api.displayNewMessageFormAsync === 'function', JSON.stringify(rep || diag).slice(0, 400));
  check('pane error: report has no subject, recipients or body', diag.length > 0 && !diag.some((d) => /Falcon teaser|buyer-x|buyer-y|Hello/.test(d)), diag.join(' ').slice(0, 300));
  await page.context().close();

  // ---- S4: on-send inside one of the individual drafts keeps its id
  ({ page, errors } = await open(browser, `${A}/commands.html`, 'compose', { settings: SETTINGS, to: ['x@buyer-x.com'], subject: 'Falcon teaser', body: forms[0].htmlBody }));
  await page.waitForFunction(() => window.__h && window.__h.onMessageSendHandler);
  let r = await runHandler(page, 'onMessageSendHandler');
  let body = await page.evaluate(() => window.__body);
  check('on-send (individual draft): completes and allows the send', r.completed && r.opts && r.opts.allowEvent === true, JSON.stringify(r));
  check('on-send (individual draft): keeps the pre-registered pixel, exactly one', JSON.stringify(pixelIds(body)) === JSON.stringify(ids[0]), JSON.stringify(pixelIds(body)));
  const sent = api(`/messages/${ids[0][0]}`);
  check('on-send (individual draft): confirmed as sent, tagged, individual', sent.state === 'sent' && sent.tag === 'Project Falcon' && sent.source === 'individual' && sent.recipients[0] === 'x@buyer-x.com', JSON.stringify(sent).slice(0, 200));
  await page.context().close();

  // ---- S5: normal on-send, then with a never-track recipient
  ({ page } = await open(browser, `${A}/commands.html`, 'compose', { settings: SETTINGS, to: ['new@buyer-n.com'], subject: 'Plain send' }));
  await page.waitForFunction(() => window.__h && window.__h.onMessageSendHandler);
  await page.evaluate(() => { window.__session['tracker.tag'] = 'Deal Two'; });
  r = await runHandler(page, 'onMessageSendHandler');
  body = await page.evaluate(() => window.__body);
  const nid = pixelIds(body)[0];
  const plain = nid ? api(`/messages/${nid}`) : {};
  check('on-send: adds a pixel, registers with tag, leaves links alone by default', r.completed && !!nid && plain.tag === 'Deal Two' && plain.sender === 'mo@example.com' && !body.includes('/l/'), JSON.stringify(plain).slice(0, 160));
  await page.context().close();

  ({ page } = await open(browser, `${A}/commands.html`, 'compose', { settings: SETTINGS, to: ['buyer@ok.com', 'Counsel@LawFirm.com'], subject: 'To counsel' }));
  await page.waitForFunction(() => window.__h && window.__h.onMessageSendHandler);
  const before = api('/messages?limit=100').messages.length;
  r = await runHandler(page, 'onMessageSendHandler');
  body = await page.evaluate(() => window.__body);
  check('on-send (never-track recipient): sends with no pixel and stores nothing', r.completed && r.opts.allowEvent === true && pixelIds(body).length === 0 && api('/messages?limit=100').messages.length === before, body.slice(0, 200));
  await page.context().close();

  // ---- S6: read pane (an email in Sent Items)
  const readBody = `<html><body><p>Hi</p><img src="${B}/o/seedmsgA000000000001.gif" width="1" height="1"></body></html>`;
  ({ page, errors } = await open(browser, `${A}/taskpane.html`, 'read', { settings: SETTINGS, body: readBody }));
  await page.getByText('Project Falcon teaser - Buyer A').first().waitFor({ timeout: 15000 });
  let t = (await page.locator('body').innerText()).replace(/\s+/g, ' ');
  check('read pane: shows this email\'s status and events', t.includes('Clicked') && t.includes('To a@buyer-a.com') && t.includes('https://example.com/dataroom') && t.includes('Human · high confidence'), t.slice(0, 300));
  await page.screenshot({ path: 'read.png', fullPage: true });
  // pinned pane: user selects an untracked email
  await page.evaluate(() => { window.__body = '<html><body>nothing</body></html>'; window.__itemChanged({ type: 'itemChanged' }); });
  await page.getByText("This email isn't tracked").waitFor({ timeout: 8000 });
  check('read pane: follows the selected email when pinned', true);
  // pinned pane: no email selected
  await page.evaluate(() => { window.Office.context.mailbox.item = null; window.__itemChanged({ type: 'itemChanged' }); });
  await page.getByText('Falcon update to two people').first().waitFor({ timeout: 8000 });
  check('read pane: falls back to the list when nothing is selected', !(await page.getByRole('tab', { name: 'This email' }).count()));
  check('read pane: no page errors', errors.length === 0, errors.join(' | '));
  await page.context().close();

  // ---- S7: mobile (iOS) handlers with the never-track list
  ({ page } = await open(browser, `${A}/commands.html`, 'ios', { settings: SETTINGS, to: [], subject: '' }));
  await page.waitForFunction(() => window.__h && window.__h.onNewMessageComposeHandler);
  r = await runHandler(page, 'onNewMessageComposeHandler');
  let sig = await page.evaluate(() => window.__sig);
  const mid = pixelIds(sig[0] || '')[0];
  check('mobile: new mail sets signature with pixel', r.completed && sig.length === 1 && !!mid && sig[0].startsWith('<b>Mo</b>'), JSON.stringify(sig).slice(0, 200));
  // a normal recipient is added
  await page.evaluate(() => { window.Office.context.mailbox.item.to.getAsync = (cb) => setTimeout(() => cb({ status: 'succeeded', value: [{ emailAddress: 'ok@buyer.com' }] }), 3); });
  await runHandler(page, 'onMessageRecipientsChangedHandler');
  check('mobile: recipients are filled in', api(`/messages/${mid}`).recipients[0] === 'ok@buyer.com');
  // a never-track recipient is added
  await page.evaluate(() => { window.Office.context.mailbox.item.to.getAsync = (cb) => setTimeout(() => cb({ status: 'succeeded', value: [{ emailAddress: 'ok@buyer.com' }, { emailAddress: 'someone@regulator.gov' }] }), 3); });
  await runHandler(page, 'onMessageRecipientsChangedHandler');
  sig = await page.evaluate(() => window.__sig);
  sess = await page.evaluate(() => window.__session);
  check('mobile: never-track recipient removes the pixel and the record', sig.length === 2 && pixelIds(sig[1]).length === 0 && sig[1].includes('<b>Mo</b>') && sess['tracker.id'] === 'blocked' && api(`/messages/${mid}`).error === 'not_found', JSON.stringify({ sig: sig[1], sess }));
  // the blocked recipient is removed again
  await page.evaluate(() => { window.Office.context.mailbox.item.to.getAsync = (cb) => setTimeout(() => cb({ status: 'succeeded', value: [{ emailAddress: 'ok@buyer.com' }] }), 3); });
  await runHandler(page, 'onMessageRecipientsChangedHandler');
  sig = await page.evaluate(() => window.__sig);
  const mid2 = pixelIds(sig[2] || '')[0];
  check('mobile: tracking resumes when the blocked recipient is removed', !!mid2 && api(`/messages/${mid2}`).recipients[0] === 'ok@buyer.com', JSON.stringify(sig[2] || '').slice(0, 120));
  // the From account is switched: the tracker may answer with another tracking domain
  await page.route(`**/messages/${mid2}`, async (route) => {
    const res = await route.fetch();
    await route.fulfill({ response: res, json: { ...(await res.json()), pixelUrl: `https://link.firm.test/o/${mid2}.gif` } });
  });
  await runHandler(page, 'onMessageFromChangedHandler');
  sig = await page.evaluate(() => window.__sig);
  check('mobile: switching From uses the pixel address the tracker returns', (sig[3] || '').includes(`https://link.firm.test/o/${mid2}.gif`), JSON.stringify(sig[3] || '').slice(0, 200));
  await browser.close();
  process.exit(summary() ? 1 : 0);
})().catch((e) => { console.error('CRASH', e); process.exit(2); });
