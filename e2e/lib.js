const { chromium } = require('playwright');
const { execSync } = require('child_process');
// Defaults are the local servers; override with E2E_API / E2E_ADDIN / E2E_KEY (and E2E_PROXY for the browser).
const B = process.env.E2E_API || 'http://localhost:8787', A = process.env.E2E_ADDIN || 'http://localhost:3000';
const KEY = process.env.E2E_KEY || 'local-owner-key-0000000000000000';
const launch = () => chromium.launch(process.env.E2E_PROXY ? { proxy: { server: process.env.E2E_PROXY } } : {});
let pass = 0, fail = 0;
const check = (name, cond, extra = '') => { cond ? pass++ : fail++; console.log(`${cond ? 'PASS' : 'FAIL'}  ${name}${cond ? '' : '  <<< ' + extra}`); };
const api = (path, method = 'GET', body, key = KEY) => {
  const d = body === undefined ? '' : `-d '${JSON.stringify(body).replace(/'/g, "'\\''")}'`;
  const out = execSync(`curl -s -X ${method} ${B}${path} -H "Authorization: Bearer ${key}" -H "Content-Type: application/json" ${d}`).toString();
  try { return JSON.parse(out); } catch { return out; }
};
// Fake office.js. `mode`: 'none' (dashboard) | 'compose' | 'read' | 'ios'
const officeStub = (mode, opts = {}) => `
(() => {
  const ok = (v) => ({ status: 'succeeded', value: v });
  const later = (cb, r) => setTimeout(() => cb && cb(r), 3);
  const O = ${JSON.stringify(opts)};
  window.__forms = []; window.__sig = []; window.__session = {}; window.__body = O.body || '<html><body><p>Hello</p><a href="https://example.com/teaser">Teaser</a></body></html>';
  const recips = (list) => ({ getAsync: (cb) => later(cb, ok((list || []).map((e) => ({ emailAddress: e })))) });
  const compose = {
    body: {
      getTypeAsync: (cb) => later(cb, ok('html')),
      getAsync: (t, cb) => later(cb, ok(window.__body)),
      setAsync: (h, o, cb) => { window.__body = h; later(cb, ok()); },
      setSignatureAsync: (h, o, cb) => { window.__sig.push(h); later(cb, ok()); },
    },
    subject: { getAsync: (cb) => later(cb, ok(O.subject || 'Sim subject')) },
    to: recips(O.to), cc: recips(O.cc), bcc: recips([]),
    from: { getAsync: (cb) => later(cb, ok({ emailAddress: O.from || 'mo@example.com' })) },
    getComposeTypeAsync: (cb) => later(cb, ok({ composeType: 'newMail' })),
    sessionData: {
      getAsync: (k, cb) => later(cb, k in window.__session ? ok(window.__session[k]) : { status: 'failed', error: { message: 'not found' } }),
      setAsync: (k, v, cb) => { window.__session[k] = v; later(cb, ok()); },
    },
    notificationMessages: { replaceAsync() {} },
  };
  const read = { to: [{ emailAddress: 'a@buyer-a.com' }], body: { getAsync: (t, cb) => later(cb, ok(window.__body)) } };
  const roaming = { _d: { trackerSettings: O.settings || {} }, get(k) { return this._d[k]; }, set(k, v) { this._d[k] = v; }, saveAsync(cb) { cb && cb(ok()); } };
  window.__roaming = roaming;
  const base = {
    AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' }, CoercionType: { Html: 'html', Text: 'text' },
    EventType: { ItemChanged: 'itemChanged' }, PlatformType: { iOS: 'iOS', Android: 'Android' },
    MailboxEnums: { ItemNotificationMessageType: { InformationalMessage: 'i', ErrorMessage: 'e' } },
    actions: { associate: (n, f) => { (window.__h = window.__h || {})[n] = f; } },
  };
  if ('${mode}' === 'none') { window.Office = { ...base, onReady: (f) => Promise.resolve().then(() => f && f({ host: null })), context: {} }; return; }
  window.Office = { ...base,
    onReady: (f) => Promise.resolve().then(() => f && f({ host: 'Outlook', platform: '${mode === 'ios' ? 'iOS' : 'OfficeOnline'}' })),
    context: {
      officeTheme: { bodyBackgroundColor: '#ffffff' }, diagnostics: { host: 'Outlook', platform: '${mode === 'ios' ? 'iOS' : 'OfficeOnline'}', version: 'sim' },
      requirements: { isSetSupported: () => true }, roamingSettings: roaming,
      mailbox: {
        userProfile: { emailAddress: O.mailbox || 'mo@example.com' },
        addHandlerAsync(t, h) { window.__itemChanged = h; }, removeHandlerAsync() {},
        // As in real Outlook, displayNewMessageForm* only exist while READING an email (Microsoft: "Applicable
        // Outlook mode: Read"); a compose-mode mailbox has neither. failNewMessageForm makes Outlook refuse.
        ...('${mode}' !== 'read' ? {} : { displayNewMessageFormAsync(p, cb) {
          if (O.failNewMessageForm) return later(cb, { status: 'failed', error: { message: O.failNewMessageForm } });
          window.__forms.push(p); later(cb, ok());
        } }),
        item: '${mode}' === 'read' ? read : compose,
      },
    },
  };
})();`;
async function open(browser, url, mode, opts = {}, ctxOpts = {}) {
  const ctx = await browser.newContext({ viewport: { width: 420, height: 900 }, ignoreHTTPSErrors: !!process.env.E2E_PROXY, ...ctxOpts });
  const page = await ctx.newPage();
  const errors = [];
  page.on('pageerror', (e) => errors.push(e.message));
  page.on('console', (m) => { if (m.type() === 'error' && !/Failed to load resource|Email Tracker:/.test(m.text())) errors.push('console: ' + m.text().slice(0, 200)); });
  // opts.storage: extra localStorage entries for the add-in (e.g. prepared copies carried over from another pane).
  const { storage, ...stubOpts } = opts;
  await page.route('https://appsforoffice.microsoft.com/**', (r) => r.fulfill({ contentType: 'text/javascript', body: officeStub(mode, stubOpts) }));
  if (opts.localStorage) await page.addInitScript((v) => localStorage.setItem('trackerSettings', v), JSON.stringify(opts.localStorage));
  if (storage) await page.addInitScript((kv) => { for (const k of Object.keys(kv)) if (kv[k] != null && localStorage.getItem(k) === null) localStorage.setItem(k, kv[k]); }, storage);
  await page.goto(url);
  return { page, ctx, errors };
}
// Runs an event handler in commands.html and waits for event.completed().
const runHandler = (page, name) => page.evaluate((n) => new Promise((res) => {
  const t = setTimeout(() => res({ completed: false }), 20000);
  window.__h[n]({ completed: (o) => { clearTimeout(t); res({ completed: true, opts: o || null }); } });
}), name);
const SETTINGS = { apiUrl: B, apiKey: KEY, trackByDefault: true, trackLinks: false, trackOnMobile: true, mobileSignatureHtml: '<b>Mo</b>', diagnostics: false };
module.exports = { chromium, launch, B, A, KEY, check, api, open, runHandler, SETTINGS, summary: () => { console.log(`\n${pass} passed, ${fail} failed`); return fail; } };
